using SharePointSmartCopy.Localization;
using System.IO;
using System.Text.Json;
using System.Threading.Channels;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using SharePointSmartCopy.Models;
using CopyStatus = SharePointSmartCopy.Models.CopyStatus;

namespace SharePointSmartCopy.Services;

// Orchestrates the full Migration API pipeline for a batch of files:
// ProvisionContainers → build package XML → encrypt blobs → upload → submit job → poll.
// With maxParallel > 1: files are round-robin partitioned into min(maxParallel, 5) concurrent SPMI jobs;
// blob uploads within each job also run at up to maxParallel concurrency.
public class MigrationJobService(SharePointService spService)
{
    // Files at or above this size get funneled through largeFileGate below, on top of the normal
    // maxParallel download slots. Each in-flight download holds the WHOLE file in memory twice —
    // once as the raw MemoryStream, again as the AES-encrypted byte[] handed to the uploader (see
    // DownloadFileDataAsync / AddFileAsync) — so several multi-GB files downloading at once can
    // exhaust the process working set. Observed 2026-07-02: OutOfMemoryException on .fastq/.czi
    // files (multi-GB genomics/microscopy) mid-download and mid-package-build on a 5,000-file run.
    private const long LargeFileThresholdBytes = 500L * 1024 * 1024; // 500 MB
    // Only this many large files may be IN MEMORY concurrently — the slot is held from download
    // start until the file's encrypted blobs finish uploading (see DownloadedFile.HoldsLargeSlot),
    // independent of maxParallel, so oversized files can't stack up multiple full in-memory copies
    // at once anywhere in the pipeline. Small files are unaffected — they never touch this gate.
    private const int MaxConcurrentLargeFiles = 2;
    // A single version at or above LargeFileThresholdBytes is NOT held in memory: it is downloaded into
    // a delete-on-close temp file, streamed through AES into a second temp file (with its MD5 computed
    // on the way) and uploaded from that file. That removes the old 2 GB-per-version ceiling (a byte[]
    // / MemoryStream cannot exceed int.MaxValue) and the raw+encrypted double copy in RAM. Versions below
    // the threshold take the original all-in-memory path, unchanged. The memory budget charges such a
    // version only for its transfer buffers (this constant), not its size.
    private const long SpilledVersionChargeBytes = 32L * 1024 * 1024;

    private static FileStream CreateSpillFile() => new(
        Path.Combine(Path.GetTempPath(), $"smartcopy-{Guid.NewGuid():N}.dl"),
        FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16,
        // DeleteOnClose: removed when the stream is disposed — and by the OS if the process dies.
        FileOptions.DeleteOnClose | FileOptions.Asynchronous | FileOptions.SequentialScan);
    // Initial concurrent-upload width for the adaptive upload gate. Deliberately well below the
    // point the upload path starts resetting connections (~12 concurrent mid-size PUTs, observed
    // 2026-07-19) — the gate then probes UPWARD from here under clean running and halves on any
    // upload interruption, so it self-tunes to the tenant/link instead of relying on a fixed cap.
    private const int UploadSoftStart = 4;
    // Hard SPMI per-batch ceiling on <File> version entries (see the batching comment further down)
    // — but it's also a hard per-FILE ceiling: one document with more versions than this can never
    // fit in any batch under the current one-package-per-batch architecture (a single file's version
    // history can't be split across separate migration jobs), so a file's own copied version count
    // must never exceed it either, regardless of what the user requested. Without this, "Copy all
    // versions" (maxVersions == 0) or a user-set cap above 250 let an outlier document form a batch
    // that fails every import and reproduces itself identically on every retry (B11).
    private const int MaxVersionsPerJob = 250;

    // In-flight content downloads, surfaced in the heartbeat so a slow large-file download reads as
    // progress instead of a silent stall (a ~1.4 GB deck took ~20 min with no visible activity,
    // 2026-07-20). Keyed by a monotonic id; value carries the file name, its total size, and start
    // time. Pure observability — never affects copy behavior.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<long, (string Name, long TotalBytes, DateTimeOffset StartUtc)> _inFlightDownloads = new();
    private long _downloadSeq;

    private long RegisterDownload(string name, long totalBytes)
    {
        var id = Interlocked.Increment(ref _downloadSeq);
        _inFlightDownloads[id] = (name, totalBytes, DateTimeOffset.UtcNow);
        return id;
    }
    private void UnregisterDownload(long id) => _inFlightDownloads.TryRemove(id, out _);

    // One-line summary of what's downloading right now, appended to the heartbeat (empty when idle).
    private string InFlightDownloadSummary()
    {
        var snapshot = _inFlightDownloads.Values.ToList();
        if (snapshot.Count == 0) return "";
        var oldest     = snapshot.OrderBy(d => d.StartUtc).First();
        var oldestSecs = (int)Math.Max(0, (DateTimeOffset.UtcNow - oldest.StartUtc).TotalSeconds);
        long totalMb   = snapshot.Sum(d => d.TotalBytes) / (1024 * 1024);
        var sizeNote   = oldest.TotalBytes > 0 ? $" ({oldest.TotalBytes / (1024.0 * 1024):N0} MB)" : "";
        return " " + Loc.T("Svc_Mig_DownloadSInFlight", snapshot.Count, totalMb, oldest.Name, sizeNote, oldestSecs);
    }

    public async Task ExecuteAsync(
        IList<(CopyJob job, CopyResult result)> fileTasks,
        OverwriteMode overwriteMode,
        int maxVersions,
        int maxParallel,
        CancellationToken cancellationToken,
        bool copyCustomColumns = false,
        List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        IProgress<(int completed, int total)>? preflightProgress = null,
        IProgress<string>? activityLog = null,
        IProgress<long>? onFilePacked = null,
        bool reapplyFolderMetadata = true,
        // Folder identities the source scan already discovered for free (see CopyService's
        // SourceFileEntry.IsFolder / scannedFoldersByJob), keyed the same way directFolderGroups is
        // below (TargetSubFolderPath.Trim('/')). When provided, replaces the ancestor "hopsUp"
        // derivation entirely — no more resolving a folder's identity by walking up from a borrowed
        // descendant file's parentReference chain, which is also what let a target-side-only path
        // segment shift the walk onto the WRONG folder (including, in one case, the target library
        // root itself). Null falls back to the old scheme, for any caller that bypasses the normal
        // scan (defensive — every current caller provides it).
        Dictionary<string, (string driveId, string itemId)>? scannedFolderIdentities = null,
        // Target paths (same key shape) of folders with no file anywhere under them. They are not ancestors of any file, so
        // without this their dates and authors were never corrected after the import (found by the live harness: an empty
        // folder kept the copy time while every folder holding files was corrected).
        IReadOnlyCollection<string>? emptyFolderKeys = null,
        // Told about every folder whose dates, people or type could not be set (path, what, why), so it reaches the saved report
        // and not only the activity log.
        Action<string, string, string>? onFolderIssue = null)
    {
        if (fileTasks.Count == 0) return;
        _packageLogins.Clear();

        // Clamp here, once, so every downstream use of maxVersions — batching's VersionsOf AND the
        // actual per-file download/upload clamp in DownloadFileDataAsync — agrees on the same
        // effective ceiling (see MaxVersionsPerJob). A no-op for the common case (a user cap already
        // at or under 250); only changes behavior for "copy all versions" (0) or a cap above 250.
        if (maxVersions == 0 || maxVersions > MaxVersionsPerJob)
        {
            activityLog?.Report(maxVersions == 0
                ? Loc.T("Svc_Mig_CopyAllVersionsRequested", MaxVersionsPerJob)
                : Loc.T("Svc_Mig_MaxVersionsExceedsThe", maxVersions, MaxVersionsPerJob, MaxVersionsPerJob));
            maxVersions = MaxVersionsPerJob;
        }

        int   preflightTotal   = fileTasks.Count;
        int[] preflightCounter = { 0 };
        preflightProgress?.Report((0, preflightTotal));

        var targetSiteUrl = fileTasks[0].job.TargetSiteUrl;
        if (string.IsNullOrEmpty(targetSiteUrl))
            throw new InvalidOperationException("TargetSiteUrl must be set on CopyJob for Migration API mode.");

        foreach (var (_, result) in fileTasks)
            result.Status = CopyStatus.Copying;

        // Adaptive gate — limits total concurrent Graph content downloads across all SPMI batches
        // and steps down concurrency when Graph throttles, then restores on a 5-second heartbeat.
        // The StepDown cooldown (2 s) prevents a burst of simultaneous 429s from cascading all the
        // way to 1 slot; in practice the controller finds an equilibrium just below the bandwidth
        // threshold and stays there, yielding much higher sustained throughput than a fixed gate
        // that repeatedly bursts → throttles → waits 6 s → bursts again.
        // Soft-start at 8 slots and ramp up to maxParallel via the restore heartbeat. Raised from 6
        // now that per-file metadata Graph calls are fetched once upfront (not per-batch during the
        // copy), so throttling is far milder and the opening burst tolerates a higher floor.
        int migrationSoftStart = Math.Min(maxParallel, 8);
        using var downloadController = new AdaptiveParallelismController(maxParallel, migrationSoftStart);
        using var largeFileGate = new SemaphoreSlim(MaxConcurrentLargeFiles);
        // Global ADAPTIVE upload gate — bounds the number of concurrent Azure blob PUTs across EVERY
        // batch. The memory budget below bounds live bytes; this bounds concurrent connections, which
        // is the resource that actually saturates. The prior per-batch cap of 4 still allowed ~12
        // simultaneous uploads with 3 batches packaging at once — enough to saturate the upload path:
        // 16 large scan files in the 300-490 MB "dead zone" (under the large-file gate, so ungated there)
        // failed with "Error while copying content to a stream" after exhausting Azure's own retries
        // (observed 2026-07-19, Parallel Copies 16). Starting small and ramping up under clean running
        // — halving on any upload interruption (see the retry loop in PrepareBatchAsync) — lets it
        // settle just below the saturation point regardless of the run's file-size mix, so a high
        // Parallel Copies slider drives download concurrency without over-driving uploads.
        using var uploadController = new AdaptiveParallelismController(maxParallel, Math.Min(maxParallel, UploadSoftStart));
        // Global BYTE budget for in-flight file payloads, shared across every concurrent batch —
        // see TransferMemoryBudget for why the count-based gates alone aren't enough (a library of
        // ~300-490 MB files slides under the large-file threshold and the per-batch pipe/upload
        // queues stack up 15+ GB of live buffers; observed 2026-07-18, 19 GB heap on a 32 GB
        // machine at Parallel Copies 5). Each file charges ~2× its total version bytes (raw
        // download + AES-encrypted copy coexist) from download start until its blobs finish
        // uploading. Sized to ~40% of machine RAM, clamped to [2 GB, 16 GB].
        //
        // This budget — not the download controller's slot count — was the real throughput limit
        // on the large-file run: at 8 GB with the 2× charge only ~4 multi-hundred-MB scans could be
        // in flight, far below the 16 download slots, yielding ~1 file/min (2026-07-18). Raising it
        // lets the download controller actually use its slots (up to where Graph throttling becomes
        // the limit). Safe to raise now that the smaller byte-per-job budget makes the batch-boundary
        // LOH compaction run regularly, so freed buffers return to the OS instead of piling into a
        // fragmented multi-GB floor. Still bounded: 40% of RAM leaves the rest for the OS, the .NET
        // runtime, WPF, and in-flight garbage between compactions.
        long machineRamBytes = GC.GetGCMemoryInfo().TotalAvailableMemoryBytes;
        var memoryBudget = new TransferMemoryBudget(
            Math.Clamp((long)(machineRamBytes * 0.40), 2L * 1024 * 1024 * 1024, 16L * 1024 * 1024 * 1024));
        activityLog?.Report(
            Loc.T("Svc_Mig_TransferMemoryBudgetGB", memoryBudget.Capacity / (1024.0 * 1024 * 1024)));
        // Registered only during the download/upload phase — NOT during analysis (metadata fetches,
        // folder enumeration). Analysis throttles are transient and shouldn't pre-damage the download
        // slot count before any file transfers have started.
        void onMigrationThrottle(TimeSpan delay, int __, int ___, string? ____) =>
            downloadController.StepDown(delay);

        // Separate adaptive gate for the pre-flight analysis loops (subfolder provisioning, existing-
        // file scan) — same backoff mechanism as downloadController but kept fully isolated from it,
        // per the isolation rationale above. Without this, those loops ran a plain fixed-width
        // Parallel.ForEachAsync(8): each worker individually waited out its own Retry-After but then
        // the full 8-wide burst resumed immediately, walking straight back into the same depleted
        // throttle budget (observed as repeated 60-120s waits back to back). This settles the width
        // below the threshold instead, same as the download gate does.
        const int AnalysisMaxParallelism = 8;
        // Soft-start + inherit any active throttle window from a prior phase/run so the first analysis
        // burst doesn't slam an already-throttled tenant (see SharePointService.CreateThrottleAwareGate).
        using var analysisController = spService.CreateThrottleAwareGate(AnalysisMaxParallelism, 3);
        void onAnalysisThrottle(TimeSpan delay, int __, int ___, string? ____) =>
            analysisController.StepDown(delay);
        if (activityLog != null)
        {
            int lastAnalysisLimit = AnalysisMaxParallelism;
            analysisController.LimitChanged += n =>
            {
                bool down = n < lastAnalysisLimit;
                lastAnalysisLimit = n;
                activityLog.Report(down
                    ? Loc.T("Svc_Mig_AnalysisSlotsThrottleBackoff", n, AnalysisMaxParallelism)
                    : Loc.T("Svc_Mig_AnalysisSlotsRecovering", n, AnalysisMaxParallelism));
            };
        }
        if (activityLog != null)
        {
            int lastDlLimit = maxParallel;
            downloadController.LimitChanged += n =>
            {
                bool down = n < lastDlLimit;
                lastDlLimit = n;
                activityLog.Report(down
                    ? Loc.T("Svc_Mig_DownloadsSlotsThrottleBackoff", n, maxParallel)
                    : Loc.T("Svc_Mig_DownloadsSlotsRecovering", n, maxParallel));
            };
        }
        if (activityLog != null)
        {
            int lastUpLimit = Math.Min(maxParallel, UploadSoftStart);
            uploadController.LimitChanged += n =>
            {
                bool down = n < lastUpLimit;
                lastUpLimit = n;
                activityLog.Report(down
                    ? Loc.T("Svc_Mig_UploadsSlotsBackingOff", n, maxParallel)
                    : Loc.T("Svc_Mig_UploadsSlotsRecovering", n, maxParallel));
            };
        }

        // LimitChanged above only fires when the adaptive gate's width actually changes — a throttle
        // landing inside the StepDown cooldown window (or one Kiota's own RetryHandler quietly retries
        // before GraphThrottleNotifyHandler reports it) produces no log line at all, showing up only
        // as an unexplained stall. Log every throttle event directly, same pattern as CopyService's
        // onThrottleLog, rate-limited so a throttle storm doesn't flood the feed.
        Action<TimeSpan, int, int, string?>? onThrottleLog = null;
        if (activityLog != null)
        {
            var throttleLogLock = new object();
            var lastThrottleLog = DateTimeOffset.MinValue;
            onThrottleLog = (delay, attempt, max, reason) =>
            {
                lock (throttleLogLock)
                {
                    var now = DateTimeOffset.UtcNow;
                    if (now - lastThrottleLog < TimeSpan.FromSeconds(5)) return;
                    lastThrottleLog = now;
                }
                activityLog.Report(Loc.T("Svc_Ver_Throttled", delay.TotalSeconds)
                    + (string.IsNullOrEmpty(reason) ? "" : $" [{reason}]"));
            };
            spService.Throttled += onThrottleLog;
        }

        // Periodic resource snapshot so a UCEERR_RENDERTHREADFAILURE crash (a native WPF failure
        // that bypasses every managed exception handler) still leaves a trail in the activity log
        // of what the process looked like in the minutes before it died. See ProcessDiagnostics.
        using var heartbeatCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var heartbeatTask = activityLog is null
            ? Task.CompletedTask
            : RunHeartbeatAsync(activityLog, heartbeatCts.Token);

        try
        {
            // Fetch shared pre-flight info concurrently — both calls are independent.
            var webInfoTask = spService.GetWebInfoAsync(targetSiteUrl);
            var siteIdTask  = spService.GetSiteIdAsync(targetSiteUrl);
            await Task.WhenAll(webInfoTask, siteIdTask);
            var (webId, webRelUrl) = webInfoTask.Result;
            var rawSiteId          = siteIdTask.Result;
            var siteId             = rawSiteId.Contains(',') ? rawSiteId.Split(',')[1] : rawSiteId;

            // Group by target drive — the manifest is built per library, so a batch that
            // spans multiple target libraries must run one pipeline per library.
            var driveGroups = fileTasks.GroupBy(t => t.job.TargetDriveId).ToList();

            foreach (var driveGroup in driveGroups)
            {
                var groupTasks = driveGroup.ToList();
                // One library failing (list-ID lookup, folder creation, ...) must not mark every OTHER library's files
                // Failed without ever trying them: contain the failure to this group and carry on with the next.
                try
                {
                // Full pre-skip task list: folder metadata (dates + Author/Editor) must cover EVERY
                // folder in the selection, not just folders of files that still need copying —
                // otherwise an up-to-date re-run can never repair folder metadata (the exact
                // scenario after a completed 123k-file migration whose folder people fields are
                // wrong: the fix must not require re-transferring anything).
                var allGroupTasks = groupTasks;
                var firstJob   = groupTasks[0].job;

                var libraryServerRelUrl = firstJob.TargetLibraryServerRelativeUrl;
                if (string.IsNullOrEmpty(libraryServerRelUrl))
                    libraryServerRelUrl = await spService.GetLibraryServerRelativeUrlAsync(firstJob.TargetDriveId);

                string listId;
                try
                {
                    listId = await spService.GetListIdByServerRelativeUrlAsync(targetSiteUrl, libraryServerRelUrl);
                }
                catch when (!string.IsNullOrEmpty(firstJob.TargetDriveId))
                {
                    // URL-based lookup can fail when the library's actual server-relative URL
                    // differs from what was stored (e.g. "Shared Documents" vs "Documents").
                    // Fall back to resolving the list ID directly from the drive via Graph.
                    var fallbackId = await spService.GetListIdFromDriveAsync(firstJob.TargetDriveId);
                    listId = fallbackId
                        ?? throw new Exception(Loc.T("Svc_Mig_CannotResolveListID", libraryServerRelUrl));
                }
                // The manifest's library TITLE is applied by the import, so it must be the library's real title. It used to be the last
                // segment of the URL, which renamed a library whose title differs from its URL name ("Project Files" is at
                // /ProjectFiles; a hyphen is dropped too) to the URL name on every Migration API copy. Found by the live harness.
                var libraryTitle = await spService.GetListTitleAsync(targetSiteUrl, listId) ?? libraryServerRelUrl.Split('/').Last();

                // Pre-create subfolders before parallel split — concurrent creates for the same path conflict.
                // Capture the returned IDs so each batch can skip re-resolving them independently.
                var subFolderPaths = groupTasks
                    .Select(t => t.job.TargetSubFolderPath)
                    .Where(p => !string.IsNullOrEmpty(p))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();
                var sharedFolderIdCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                sharedFolderIdCache[string.Empty] = firstJob.TargetParentItemId;

                // Folder SharePoint UniqueIds (server-relative URL → GUID), resolved at most once each
                // and shared across ALL batches. The deep folder tree repeats every batch; resolving it
                // per batch multiplied the throttle exposure that was returning null GUIDs and breaking
                // the manifest. Resolved resiliently (retry-until-success) so throttling slows, not fails.
                var sharedFolderUniqueIdCache =
                    new System.Collections.Concurrent.ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                // The Graph-based "is the target empty?" fast path was REMOVED here. Graph's folder
                // listing lags behind SharePoint's content database after an SPMI import — for a while
                // after a migration writes files, Graph still reports the folder empty. On an overwrite
                // re-run that false "empty" skipped the entire existing-file scan, so nothing got
                // deleted and every file bounced off SPMI as "already exists" (reproduced 2026-07-02:
                // fresh target imported 100%, an immediate second pass failed 100%). Always run the scan
                // below — it reads the content DB via SP REST (no lag) and is cheap on empty folders.
                var targetIsEmpty = false;

                // Adaptive gate scoped tightly to just these two pre-flight loops — subscribed only
                // for their duration so throttles here don't bleed into the download-phase controller
                // (and vice versa), matching the isolation already used for onMigrationThrottle below.
                var sharedExistingByFolder = new System.Collections.Concurrent.ConcurrentDictionary<
                    string, Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>(
                    StringComparer.OrdinalIgnoreCase);
                spService.Throttled += onAnalysisThrottle;
                try
                {
                    if (subFolderPaths.Count > 0)
                    {
                        activityLog?.Report(Loc.T("Svc_Mig_ProvisioningTargetSubfolder", subFolderPaths.Count, (subFolderPaths.Count == 1 ? "" : "s")));
                        var cacheLock = new object();
                        // Outer MaxDegreeOfParallelism just provides enough lanes; analysisController's
                        // own semaphore (capped at AnalysisMaxParallelism, shrunk on throttle) is what
                        // actually governs live concurrency — the segment cache
                        // (SharePointService._folderSegmentCache) makes concurrent creates safe: races on
                        // shared path prefixes resolve via 409 conflict recovery, and the cache ensures
                        // each unique segment is created at most once.
                        await Parallel.ForEachAsync(subFolderPaths,
                            new ParallelOptions { MaxDegreeOfParallelism = AnalysisMaxParallelism, CancellationToken = cancellationToken },
                            async (folderPath, ct) =>
                            {
                                await analysisController.WaitAsync(ct);
                                try
                                {
                                    var id = await spService.GetOrCreateFolderPathAsync(
                                        firstJob.TargetDriveId, firstJob.TargetParentItemId, folderPath);
                                    lock (cacheLock) sharedFolderIdCache[folderPath] = id;
                                }
                                finally { analysisController.Release(); }
                            });
                    }

                    // Build the target-folder file listing once and share across all SPMI batches.
                    // Without sharing, N parallel batches each independently fetch all M folders = N×M calls.
                    // With sharing: M calls total (parallel at up to 8, adaptively), then all batches read
                    // the snapshot.
                    if (targetIsEmpty)
                    {
                        // Nothing exists — populate empty listings with no Graph calls at all. The per-batch
                        // pre-flight fast-path then treats every file as new (no scan, no zombie checks).
                        activityLog?.Report(Loc.T("Svc_Mig_TargetIsEmptySkipping"));
                        foreach (var key in sharedFolderIdCache.Keys)
                            sharedExistingByFolder[key] = new Dictionary<string, (string ItemId, DateTimeOffset? Modified)>(StringComparer.OrdinalIgnoreCase);
                    }
                    else
                    {
                        activityLog?.Report(Loc.T("Svc_Mig_ScanningTargetFolderFor", sharedFolderIdCache.Count, (sharedFolderIdCache.Count == 1 ? "" : "s")));
                        await Parallel.ForEachAsync(sharedFolderIdCache,
                            new ParallelOptions { MaxDegreeOfParallelism = AnalysisMaxParallelism, CancellationToken = cancellationToken },
                            async (kvp, ct) =>
                            {
                                await analysisController.WaitAsync(ct);
                                try
                                {
                                    // Graph + SP REST merged: REST sees leftovers from aborted SPMI
                                    // imports that Graph omits (see FetchTargetFolderSnapshotAsync).
                                    var folderRelUrl = string.IsNullOrEmpty(kvp.Key)
                                        ? libraryServerRelUrl
                                        : $"{libraryServerRelUrl}/{kvp.Key}";
                                    sharedExistingByFolder[kvp.Key] = await FetchTargetFolderSnapshotAsync(
                                        firstJob.TargetDriveId, kvp.Value, targetSiteUrl, folderRelUrl);
                                }
                                finally { analysisController.Release(); }
                            });

                        // Diagnostic tally: how many existing files the scan actually found, and via
                        // which source. REST-supplied entries carry an empty ItemId (Graph entries carry
                        // a real one), so we can split the two without extra bookkeeping. If this reports
                        // 0 on an overwrite re-run whose target clearly has files, the scan itself is the
                        // fault (not the delete) — and the Graph/REST split says which listing went blind.
                        int totalExisting = sharedExistingByFolder.Values.Sum(d => d.Count);
                        int restOnly      = sharedExistingByFolder.Values.Sum(d => d.Count(e => string.IsNullOrEmpty(e.Value.ItemId)));
                        activityLog?.Report(
                            Loc.T("Svc_Mig_ExistingFileScanFile", totalExisting) + " " +
                            Loc.T("Svc_Mig_GraphSawRESTOnly", totalExisting - restOnly, restOnly));
                    }
                }
                finally
                {
                    spService.Throttled -= onAnalysisThrottle;
                }

                // A file matched by name here will be re-evaluated (and, for Skip, always skipped) later
                // in the per-batch pre-flight anyway, so fetching its metadata/versions for batching below
                // is wasted work for anything that turns out skippable. On a mostly-already-copied library
                // that waste dominates — thousands of metadata calls for files that were never going to be
                // copied, which is what exhausts the tenant's Graph rate limit and causes throttling to
                // bleed into the (much smaller) real download work. Overwrite always needs every file's
                // metadata (it re-copies everything unconditionally), so this only applies to Skip and If
                // Newer — and If Newer additionally needs the source's modified date to decide, so it gets
                // a cheap metadata-ONLY bulk fetch (1 sub-request/file) for just the existing subset,
                // rather than the full metadata+version fetch (2 sub-requests/file) below.
                if (overwriteMode is OverwriteMode.Skip or OverwriteMode.IfNewer)
                {
                    var existingAtTarget = new List<(CopyJob job, CopyResult result, DateTimeOffset? TargetModified)>();
                    var newAtTarget = new List<(CopyJob job, CopyResult result)>();
                    foreach (var t in groupTasks)
                    {
                        var subPath = t.job.TargetSubFolderPath ?? string.Empty;
                        if (sharedExistingByFolder.TryGetValue(subPath, out var existing) &&
                            existing.TryGetValue(t.job.SourceName, out var existingEntry))
                            existingAtTarget.Add((t.job, t.result, existingEntry.Modified));
                        else
                            newAtTarget.Add(t);
                    }

                    List<(CopyJob job, CopyResult result)> toProcess;
                    int preskipped;
                    if (overwriteMode == OverwriteMode.Skip)
                    {
                        foreach (var t in existingAtTarget) t.result.Status = CopyStatus.Skipped;
                        preskipped = existingAtTarget.Count;
                        toProcess = newAtTarget;
                    }
                    else // IfNewer
                    {
                        // Source modified dates captured during the scan walk (job.SourceModified) decide
                        // skip-vs-copy with ZERO Graph calls. Only jobs built outside the walk (single-file
                        // picks → SourceModified null) still need the bulk fetch. VERIFIED (114k-file run,
                        // 2026-07-01): fetching all 114k dates here took 22 minutes under throttling and
                        // still left 110k unresolved — which the "undetermined → needs copy" fallback then
                        // misrouted into hours of per-file re-checking. Dates in hand make that impossible.
                        var needsFetch = existingAtTarget
                            .Where(t => t.job.SourceModified == null)
                            .ToList();
                        Dictionary<string, DateTimeOffset?> modDates;
                        if (needsFetch.Count > 0)
                        {
                            activityLog?.Report(Loc.T("Svc_Mig_CheckingModifiedDatesFor", needsFetch.Count));
                            var modDateProgress = new Progress<int>(d =>
                                activityLog?.Report(Loc.T("Svc_Mig_CheckingModifiedDates", d, needsFetch.Count)));
                            modDates = await spService.FetchModifiedDatesAsync(
                                needsFetch.Select(t => (t.job.SourceDriveId, t.job.SourceItemId)).ToList(),
                                maxConcurrency: 6, progress: modDateProgress, ct: cancellationToken);
                        }
                        else
                        {
                            modDates = [];
                        }

                        var stillNeedsCopy = new List<(CopyJob job, CopyResult result)>();
                        preskipped = 0;
                        int undetermined = 0;
                        foreach (var t in existingAtTarget)
                        {
                            // Undetermined (no scan-captured date AND fetch failed even after retries) is
                            // treated as needing a copy, not silently skipped — the full pass below will
                            // resolve it for real, same fallback direction the cache-miss handling
                            // elsewhere in this file already uses.
                            var srcModified = t.job.SourceModified
                                ?? (modDates.TryGetValue(t.job.SourceItemId, out var fetched) ? fetched : null);
                            if (srcModified.HasValue && t.TargetModified.HasValue &&
                                TimestampComparer.IsUpToDate(srcModified.Value, t.TargetModified.Value))
                            {
                                t.result.Status       = CopyStatus.Skipped;
                                t.result.ErrorMessage  = CopyResult.UpToDate;
                                preskipped++;
                            }
                            else
                            {
                                if (!srcModified.HasValue) undetermined++;
                                stillNeedsCopy.Add((t.job, t.result));
                            }
                        }
                        // Surfaced so a repeat of the 114k-file throttle storm (2026-07-01, see
                        // FetchModifiedDatesAsync) is visible immediately instead of only showing up as
                        // an inexplicably low skip rate discovered many minutes later.
                        if (undetermined > 0)
                            activityLog?.Report(Loc.T("Svc_Mig_FileSHadNo", undetermined));
                        toProcess = stillNeedsCopy.Concat(newAtTarget).ToList();
                    }

                    if (preskipped > 0)
                    {
                        int done = Interlocked.Add(ref preflightCounter[0], preskipped);
                        preflightProgress?.Report((done, preflightTotal));
                        activityLog?.Report(Loc.T("Svc_Mig_OfAlreadyUpTo", preskipped, groupTasks.Count));
                    }
                    groupTasks = toProcess;
                }
                // Source folder created/modified metadata (relative path → metadata; "" = library root),
                // so the manifest's SPFolder objects carry real dates/authors instead of a placeholder,
                // and the post-import REST correction pass can set folder Author/Editor (which SPMI's
                // <Folder> element does not honor). Built from allGroupTasks — the FULL pre-skip
                // selection — not the needs-copy subset: folder metadata repair must cover every
                // folder even on a fully-up-to-date re-run where nothing transfers (the repair path
                // for an already-completed migration with wrong folder people fields).
                // Key by the slash-trimmed path so it matches the SPFolder `relPath` keys the manifest
                // builder uses (which come from TargetSubFolderPath.Trim('/')).
                //
                // reapplyFolderMetadata=true (default) derives folder metadata from allGroupTasks — the
                // FULL pre-skip selection — so folder dates/authors are repaired for every folder even on
                // a fully-up-to-date re-run where nothing transfers (the repair path for an already-
                // completed migration with wrong folder people fields). reapplyFolderMetadata=false
                // derives from groupTasks (the needs-copy subset only), so a repeated "mostly skipped"
                // run fetches metadata for just the handful of folders receiving new files instead of
                // every folder in the library — the per-folder fetch is the biggest fixed pre-transfer
                // cost and it otherwise does not shrink with the skip rate. Existing target folders keep
                // their current metadata either way (SPMI doesn't re-stamp folders it isn't creating).
                var folderMetaSource = reapplyFolderMetadata ? allGroupTasks : groupTasks;
                var directFolderGroups = folderMetaSource
                    .Where(t => !string.IsNullOrEmpty(t.job.TargetSubFolderPath))
                    .GroupBy(t => t.job.TargetSubFolderPath!.Trim('/'), StringComparer.OrdinalIgnoreCase)
                    .Where(g => g.Key.Length > 0)
                    .ToDictionary(g => g.Key,
                        g => (driveId: g.First().job.SourceDriveId, sampleFileItemId: g.First().job.SourceItemId),
                        StringComparer.OrdinalIgnoreCase);

                // A folder containing ONLY subfolders — no file directly inside it — never appears as
                // a key in directFolderGroups, so without this it would silently keep
                // MigrationPackageBuilder's hardcoded placeholder date. Every ancestor segment of
                // every file's path needs an entry (same expansion used for folderGuids below), not
                // just paths that happen to hold a file directly.
                var allAncestorFolderPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var key in directFolderGroups.Keys)
                {
                    var segs = key.Split('/');
                    for (int i = 1; i <= segs.Length; i++)
                        allAncestorFolderPaths.Add(string.Join('/', segs[..i]));
                }

                if (reapplyFolderMetadata && emptyFolderKeys != null)
                    foreach (var p in emptyFolderKeys)
                    {
                        var segs = p.Trim('/').Split('/', StringSplitOptions.RemoveEmptyEntries);
                        for (int i = 1; i <= segs.Length; i++)
                            allAncestorFolderPaths.Add(string.Join('/', segs[..i]));
                    }

                Dictionary<string, FileMetadata> folderMetadata;
                if (scannedFolderIdentities != null)
                {
                    // Go straight to each folder's real item id — no ancestor hop-walk, no ProgId
                    // probe (see FetchFolderMetadataByIdentityAsync for why both are safe to skip
                    // here). A path in allAncestorFolderPaths but absent from scannedFolderIdentities
                    // means the scan never saw it (unexpected — every ordinary folder should have an
                    // entry) and is simply skipped, same "keep placeholder" contract as a fetch failure.
                    var byIdentityInput = allAncestorFolderPaths
                        .Where(p => scannedFolderIdentities.ContainsKey(p))
                        .Select(p => (folderKey: p, scannedFolderIdentities[p].driveId, scannedFolderIdentities[p].itemId))
                        .ToList();
                    // Distinct from a fetch failure below: these paths were never even attempted,
                    // because the scan phase never produced an identity for them at all (a key-
                    // matching gap between the scan's folder walk and this ancestor-path expansion,
                    // NOT a Graph throttling/lookup failure — see the 2026-08-04 investigation).
                    var unscannedAncestorPaths = allAncestorFolderPaths
                        .Where(p => !scannedFolderIdentities.ContainsKey(p))
                        .ToList();
                    if (byIdentityInput.Count > 0)
                        activityLog?.Report(Loc.T("Svc_Mig_FetchingMetadataForFolders", byIdentityInput.Count));
                    var byIdentityProgress = new Progress<int>(d =>
                    {
                        if (byIdentityInput.Count > 20 && (d % 100 == 0 || d == byIdentityInput.Count))
                            activityLog?.Report(Loc.T("Svc_Mig_FetchingFolderMetadata", d, byIdentityInput.Count));
                    });
                    var (byIdentityMetadata, byIdentityFailures) = await spService.FetchFolderMetadataByIdentityAsync(
                        byIdentityInput, maxConcurrency: 6, progress: byIdentityProgress, ct: cancellationToken);
                    folderMetadata = byIdentityMetadata;
                    if (unscannedAncestorPaths.Count > 0)
                    {
                        // Show ALL of them (not just a sample) while this is under active investigation
                        // (2026-08-04) — whether the deepest entry (the job's own folder, added via
                        // ownKey in CopyService) is present or absent among these tells us whether this
                        // is an out-of-scope destination-path prefix (benign — those ancestor segments
                        // were never part of this job's own scanned source tree, e.g. a manually
                        // retargeted single-folder copy) or a genuine ownKey-registration bug.
                        var unscannedExamples = string.Join(" | ", unscannedAncestorPaths.OrderBy(p => p.Length));
                        activityLog?.Report(Loc.T("Svc_Mig_FolderSHadNo", unscannedAncestorPaths.Count, unscannedExamples));
                    }
                    if (byIdentityFailures.Count > 0)
                    {
                        var failureExamples = string.Join(" | ", byIdentityFailures.Take(3).Select(f => $"{f.FolderKey}: {f.Error}"));
                        activityLog?.Report(Loc.T("Svc_Mig_FolderSFailedThe", byIdentityFailures.Count, failureExamples));
                        foreach (var f in byIdentityFailures) onFolderIssue?.Invoke(f.FolderKey, Loc.T("Svc_FolderIssueMetadata"), f.Error);
                    }
                    // Root is a separate concern in both schemes — same call as the old path,
                    // just with an empty non-root list so only its dedicated root branch runs.
                    var rootOnly = await spService.FetchFolderMetadataAsync(
                        allGroupTasks[0].job.SourceDriveId, [], maxConcurrency: 1, ct: cancellationToken);
                    if (rootOnly.TryGetValue(string.Empty, out var rootMeta))
                        folderMetadata[string.Empty] = rootMeta;
                }
                else
                {
                    // OLD SCHEME — kept only as a fallback for a caller that bypasses the normal scan
                    // (every current caller provides scannedFolderIdentities). Resolves a folder's
                    // identity by borrowing a descendant file's parentReference chain and walking up
                    // "hopsUp" extra levels — still ID-based, so folder/file names containing
                    // '#'/'%'/'+' are unaffected.
                    var folderMetaInput = new List<(string folderKey, string driveId, string sampleFileItemId, int hopsUp)>();
                    foreach (var path in allAncestorFolderPaths)
                    {
                        if (directFolderGroups.TryGetValue(path, out var direct))
                        {
                            folderMetaInput.Add((path, direct.driveId, direct.sampleFileItemId, 0));
                            continue;
                        }
                        var pathDepth = path.Count(c => c == '/') + 1;
                        var prefix    = path + "/";
                        int bestDepth = int.MaxValue;
                        (string driveId, string sampleFileItemId)? best = null;
                        foreach (var (leafPath, leafInfo) in directFolderGroups)
                        {
                            if (!leafPath.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                            var leafDepth = leafPath.Count(c => c == '/') + 1;
                            if (leafDepth < bestDepth) { bestDepth = leafDepth; best = leafInfo; }
                        }
                        if (best.HasValue)
                            folderMetaInput.Add((path, best.Value.driveId, best.Value.sampleFileItemId, bestDepth - pathDepth));
                    }
                    if (folderMetaInput.Count > 0)
                        activityLog?.Report(Loc.T("Svc_Mig_FetchingMetadataForFolders", folderMetaInput.Count));
                    var folderProgress = new Progress<int>(d =>
                    {
                        if (folderMetaInput.Count > 20 && (d % 100 == 0 || d == folderMetaInput.Count))
                            activityLog?.Report(Loc.T("Svc_Mig_FetchingFolderMetadata", d, folderMetaInput.Count));
                    });
                    folderMetadata = await spService.FetchFolderMetadataAsync(
                        allGroupTasks[0].job.SourceDriveId, folderMetaInput, maxConcurrency: 6,
                        progress: folderProgress, ct: cancellationToken);
                }
                // Surfaced so a repeat of the "silently placeholder-dated folder" symptom is visible
                // immediately in the log instead of only being discovered by eye in SharePoint later.
                // Same formula shape as the old scheme (folderMetaInput.Count - folderMetadata.Count,
                // where folderMetaInput always had exactly one entry per ancestor path).
                // Only reported here for the OLD SCHEME (scannedFolderIdentities == null): the new
                // scheme above already breaks this same gap down into "never scanned" vs. "Graph
                // lookup failed" — reporting the generic count again here would re-assert the wrong
                // "after retries" framing for a folder that was never scanned at all.
                if (scannedFolderIdentities == null)
                {
                    int foldersMissingMetadata = allAncestorFolderPaths.Count - folderMetadata.Count;
                    if (foldersMissingMetadata > 0)
                        activityLog?.Report(Loc.T("Svc_Mig_FolderSCouldNot", foldersMissingMetadata));
                }

                // Post-import correction: SPMI's <Folder> manifest element doesn't honor
                // Author/ModifiedBy (confirmed 2026-07-08 — even a brand-new folder creation still
                // attributes to the importing account), unlike <File>, which sets both correctly via
                // the same GetUserId/UserGroup.xml mechanism. Patch every folder we have source
                // metadata for directly via REST — the WHOLE selection (root and every nested level),
                // regardless of which batch (or whether ANY batch) touched which folder. Re-sends
                // date alongside Author/Editor in the same call (see PatchFolderMetadataAsync) since
                // a separate author-only write would otherwise reset Modified to "now".
                async Task CorrectFolderMetadataAsync()
                {
                    // Also includes folders whose ONLY correction need is color (see FileMetadata.
                    // ColorTag/ColorHex) — SPMI's <Folder> manifest element carries neither
                    // Author/ModifiedBy nor color, so a folder with no author/editor to fix but a
                    // source color set would otherwise never reach PatchFolderMetadataAsync at all.
                    var foldersNeedingAuthorFix = folderMetadata
                        .Where(kv => !string.IsNullOrEmpty(kv.Value.CreatedByEmail) || !string.IsNullOrEmpty(kv.Value.ModifiedByEmail)
                                  || !string.IsNullOrEmpty(kv.Value.ColorTag) || !string.IsNullOrEmpty(kv.Value.ColorHex)
                                  || !string.IsNullOrEmpty(kv.Value.ContentTypeName)
                                  // both people without an email: the pass still stamps them as the System Account (see PatchFolderMetadataAsync); not the library root, which has no folder item to write
                                  || (!string.IsNullOrEmpty(kv.Key) && (kv.Value.CreatedDateTime != null || kv.Value.ModifiedDateTime != null)))
                        .ToList();
                    // Distinguish "we never had a source email to try" (folderMetadata's CreatedByEmail/
                    // ModifiedByEmail came back null — GetIdentityEmail found no email/UPN on the Graph
                    // identity for that folder) from "we tried and SharePoint rejected it" — these look
                    // identical to the user (folder still shows the importing account) but have completely
                    // different causes and fixes, and conflating them was making this hard to diagnose.
                    // Counted from its own predicate, NOT by subtracting the list above: once that list
                    // also admits color-only folders, subtraction silently stops counting a folder that
                    // genuinely has no source email but does have a color — exactly the case this
                    // warning exists to surface.
                    // One line for every folder missing Created By and/or Modified By (it used to be two overlapping lines, one for
                    // "both" and one for "one of them", which read like the same note twice).
                    int foldersMissingPeople = folderMetadata
                        .Count(kv => string.IsNullOrEmpty(kv.Value.CreatedByEmail) || string.IsNullOrEmpty(kv.Value.ModifiedByEmail));
                    if (foldersMissingPeople > 0)
                        activityLog?.Report(Loc.T("Svc_Mig_FolderPeopleMissing", foldersMissingPeople));
                    if (foldersNeedingAuthorFix.Count == 0) return;

                    activityLog?.Report(Loc.T("Svc_Mig_CorrectingFolderMetadataDates", foldersNeedingAuthorFix.Count, folderMetadata.Count));
                    int authorFixFailures = 0;
                    int authorFixDone = 0;
                    // Color failures are counted SEPARATELY from metadata failures. Folder color has no
                    // supported write API and its field names are unverified, so a tenant where it can't
                    // be applied is expected — letting that inflate authorFixFailures would make every
                    // run report "could not correct metadata" for every folder and destroy the
                    // diagnostic signal the messages below were built to preserve.
                    int colorFailures = 0;
                    var sampleErrors = new System.Collections.Concurrent.ConcurrentBag<string>();
                    var sampleColorErrors = new System.Collections.Concurrent.ConcurrentBag<string>();
                    await Parallel.ForEachAsync(foldersNeedingAuthorFix,
                        new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = cancellationToken },
                        async (kv, ct) =>
                        {
                            var (relKey, meta) = kv;
                            var folderRelUrl = string.IsNullOrEmpty(relKey) ? libraryServerRelUrl : $"{libraryServerRelUrl}/{relKey}";
                            var guid = await GetCachedFolderUniqueIdAsync(sharedFolderUniqueIdCache, targetSiteUrl, folderRelUrl, ct);
                            if (string.IsNullOrEmpty(guid))
                            {
                                Interlocked.Increment(ref authorFixFailures);
                                var unresolved = Loc.T("Svc_Mig_CouldNotResolveTarget", (relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey));
                                sampleErrors.Add(unresolved);
                                onFolderIssue?.Invoke(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey, Loc.T("Svc_FolderIssueMetadata"), unresolved);
                            }
                            else
                            {
                                // Date and author go in the SAME call: a separate author-only write
                                // after SPMI already set the correct date would bump Modified back to
                                // "now" as a side effect (see PatchFolderMetadataAsync's doc comment).
                                // folderRelUrl is the folder's server-relative path, which the
                                // foldercoloring endpoint needs (it's path-based, not ID-based).
                                // The folder's content type (a Document Set, say) goes on first: that write bumps Modified,
                                // and the correction below then puts the source dates and authors back.
                                var ctErr = await spService.SetFolderContentTypeAsync(targetSiteUrl, listId, guid!, meta.ContentTypeName, ct);
                                if (ctErr != null)
                                {
                                    Interlocked.Increment(ref colorFailures);   // reported with the informational folder notes
                                    sampleColorErrors.Add($"{(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey)}: {ctErr}");
                                    onFolderIssue?.Invoke(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey, Loc.T("Svc_FolderIssueContentType"), ctErr);
                                }
                                var (err, colorWarning) = await spService.PatchFolderMetadataAsync(
                                    targetSiteUrl, listId, guid!, meta.CreatedDateTime, meta.ModifiedDateTime,
                                    meta.CreatedByEmail, meta.ModifiedByEmail, meta.ColorTag, meta.ColorHex,
                                    folderServerRelativeUrl: folderRelUrl);
                                if (err != null)
                                {
                                    Interlocked.Increment(ref authorFixFailures);
                                    sampleErrors.Add($"{(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey)}: {err}");
                                    onFolderIssue?.Invoke(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey, Loc.T("Svc_FolderIssueMetadata"), err);
                                }
                                if (colorWarning != null)
                                {
                                    Interlocked.Increment(ref colorFailures);
                                    sampleColorErrors.Add($"{(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey)}: {colorWarning}");
                                }
                            }
                            // Previously silent for the whole pass — on a large tree under sustained
                            // throttling this ran for tens of minutes with zero visible progress,
                            // indistinguishable from a hang (a real run: 39 minutes of nothing but
                            // throttle-wait lines). Mirrors the "Fetching folder metadata: N / M"
                            // reporting already used for the fetch phase just before this one.
                            int done = Interlocked.Increment(ref authorFixDone);
                            if (foldersNeedingAuthorFix.Count > 20 && (done % 100 == 0 || done == foldersNeedingAuthorFix.Count))
                                activityLog?.Report(Loc.T("Svc_Mig_CorrectingFolderMetadata", done, foldersNeedingAuthorFix.Count));
                        });
                    // Never silent: a failure here leaves that folder attributed to the importing
                    // account rather than crashing the run — surfaced with actual error text (not
                    // just a count) so a real cause (e.g. the source's real author/editor not
                    // existing as a resolvable account on the target — expected in a cross-tenant
                    // migration, since SharePoint literally cannot attribute a Person field to an
                    // account that doesn't exist there) is visible immediately instead of triggering
                    // another guess-and-check round.
                    if (authorFixFailures > 0)
                    {
                        var examples = string.Join(" | ", sampleErrors.Distinct().Take(3));
                        activityLog?.Report(Loc.T("Svc_Mig_CouldNotCorrectMetadata", authorFixFailures, examples));
                    }
                    else
                    {
                        activityLog?.Report(Loc.T("Svc_Mig_FolderMetadataVerifiedFor", foldersNeedingAuthorFix.Count));
                    }
                    // Separate line, and deliberately worded as informational: dates and authorship
                    // succeeded above regardless. Folder color has no supported write API, so a tenant
                    // that rejects it is an expected outcome, not a migration failure.
                    if (colorFailures > 0)
                    {
                        var colorExamples = string.Join(" | ", sampleColorErrors.Distinct().Take(2));
                        activityLog?.Report(Loc.T("Svc_Mig_FolderColorCouldNot", colorFailures, colorExamples));
                    }
                }

                // Post-import correction: ProgId (e.g. "OneNote.Notebook" for OneNote notebook
                // folders) is what tells SharePoint's UI a folder is a special container rather
                // than a plain folder — without it, a copied OneNote notebook shows up as an
                // ordinary folder full of .onetoc2/.one files instead of opening in the OneNote
                // web app (2026-07-10 investigation). MigrationPackageBuilder now emits the
                // source's real ProgId in the manifest, but going by the same "SPMI's <Folder>
                // element silently drops fields not in {TimeCreated, TimeLastModified}" pattern
                // already confirmed for Author/ModifiedBy, that's unlikely to be honored on
                // import — so it's patched via the same kind of REST write afterward, unverified
                // against a live tenant until this run.
                async Task CorrectProgIdAsync()
                {
                    var foldersNeedingProgIdFix = folderMetadata
                        .Where(kv => !string.IsNullOrEmpty(kv.Value.ProgId))
                        .ToList();
                    if (foldersNeedingProgIdFix.Count == 0) return;

                    activityLog?.Report(Loc.T("Svc_Mig_CorrectingSpecialFolderS", foldersNeedingProgIdFix.Count));
                    int progIdFixFailures = 0;
                    var progIdErrors = new System.Collections.Concurrent.ConcurrentBag<string>();
                    await Parallel.ForEachAsync(foldersNeedingProgIdFix,
                        new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = cancellationToken },
                        async (kv, ct) =>
                        {
                            var (relKey, meta) = kv;
                            var folderRelUrl = string.IsNullOrEmpty(relKey) ? libraryServerRelUrl : $"{libraryServerRelUrl}/{relKey}";
                            var guid = await GetCachedFolderUniqueIdAsync(sharedFolderUniqueIdCache, targetSiteUrl, folderRelUrl, ct);
                            if (string.IsNullOrEmpty(guid))
                            {
                                Interlocked.Increment(ref progIdFixFailures);
                                var unresolved = Loc.T("Svc_Mig_CouldNotResolveTarget", (relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey));
                                progIdErrors.Add(unresolved);
                                onFolderIssue?.Invoke(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey, Loc.T("Svc_FolderIssueSpecialType"), unresolved);
                                return;
                            }
                            var err = await spService.PatchFolderProgIdAsync(targetSiteUrl, listId, guid!, meta.ProgId!);
                            if (err != null)
                            {
                                Interlocked.Increment(ref progIdFixFailures);
                                progIdErrors.Add($"{(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey)}: {err}");
                                onFolderIssue?.Invoke(relKey.Length == 0 ? Loc.T("Svc_Ver_LibraryRoot") : relKey, Loc.T("Svc_FolderIssueSpecialType"), err);
                            }
                        });
                    if (progIdFixFailures > 0)
                    {
                        var examples = string.Join(" | ", progIdErrors.Distinct().Take(3));
                        activityLog?.Report(Loc.T("Svc_Mig_CouldNotCorrectProgId", progIdFixFailures, examples));
                    }
                    else
                    {
                        activityLog?.Report(Loc.T("Svc_Mig_SpecialFolderAssociationVerified", foldersNeedingProgIdFix.Count));
                    }
                }

                if (groupTasks.Count == 0)
                {
                    // Whole drive group already copied — nothing to import, but the folder metadata
                    // correction still runs. This is the cheap repair path for a completed migration
                    // whose folder dates/people are wrong: re-run the same selection in Copy-If-Newer,
                    // every file skips, and this pass patches every folder without re-transferring
                    // anything.
                    await CorrectFolderMetadataAsync();
                    await CorrectProgIdAsync();
                    continue;
                }

                // Split into SEQUENTIAL jobs small enough that SharePoint imports them cleanly. Above a
                // ceiling SP fails every SPListItem with "Missing file info for list item" → the
                // 100-failure threshold → whole job cancels.
                //
                // VERIFIED: the ceiling is on the total number of manifest VERSION ENTRIES, NOT file
                // count. A file with N versions contributes ~N <File> entries, so a 120-file batch of
                // 3-version documents (~480 entries) fails while 120 single-version files (~120 entries)
                // succeed. So batch by total version count, not file count — otherwise version-heavy
                // regions (e.g. edited documents) blow the limit at far fewer files.
                //
                // This requires version counts up front: a one-time parallel "analyze" pass (memory-
                // light — counts only). Batches then stay large in single-version regions and shrink
                // automatically where files have many versions.
                // CALIBRATION RESULTS (2026-06-28): the SPMI "Missing file info" ceiling is DATA-DEPENDENT
                // (subfolder depth lowers it). On the deeply-nested SOW set (351 subfolders): 200 and 120
                // BOTH fail every batch; the 590-file SOW subset imported clean at ~100. So 100 is the
                // proven-safe value for deep structures. (120 was fine on flatter data — don't assume a
                // single global number.) Keep at 100 unless re-verified on the exact target structure.
                // The "Missing file info" failures came from the redundant standalone SPListItem objects
                // (now omitted — see MigrationPackageBuilder.EmitStandaloneListItems), which also tripped
                // the 100-error job-cancel threshold and forced tiny batches. With SPFile-only manifests
                // there's no per-item list-item error, so the old 120/133/200 "ceilings" (which were that
                // threshold, not a real SP limit) no longer apply. Raising to 200 to cut the job count for
                // 120k; verify a clean run, then try higher (250) if it holds.
                // MaxVersionsPerJob is now a class-level constant (see its declaration) — maxVersions
                // itself is clamped to it at the top of ExecuteAsync, so VersionsOf below can never
                // see a per-file raw count whose clamped value exceeds this ceiling (B11).
                const int MaxItemsPerJob    = 250;
                // Byte budget alongside the entry budgets. This is what actually shapes batches for a
                // large-file library, since the 250-item cap never bites when files are big. It is the
                // key latency lever: an import fires only when a WHOLE batch finishes packaging, so a
                // large byte budget means the first import waits for that many GB of scans to download
                // → encrypt → upload before ANY of it starts importing. On a library of multi-hundred-MB
                // scan files a 10 GB budget produced ~34-40-file batches that took ~2 HOURS to
                // package before the first import even began (2026-07-18: 100+ min in, zero imports).
                // 2 GB → ~5-7 such scans per batch → first import in ~20-25 min, and imports then flow
                // continuously overlapping ongoing packaging instead of arriving in ~2-hour waves. It
                // also means the batch-boundary LOH compaction (see CompactLargeObjectHeap) actually
                // runs regularly instead of never, and a fatal abort costs a handful of files, not 40.
                // Small-file regions are unaffected — they still fill to the 250-item cap well under 2 GB.
                const long MaxBytesPerJob   = 2L * 1024 * 1024 * 1024;

                activityLog?.Report(Loc.T("Svc_Mig_AnalyzingFilesForVersion", groupTasks.Count));
                var sizingProgress = new Progress<int>(d =>
                    activityLog?.Report(Loc.T("Svc_Mig_AnalyzingFilesForBatching", d, groupTasks.Count)));
                // Fetch metadata + versions for the whole group ONCE, upfront, into a cache the download
                // producer reuses — so the producer makes no Graph metadata calls during the copy (those
                // per-batch $batch calls were being silently throttled and stalling the pipeline). This
                // 6-wide: leaves more SP API quota headroom for container provisioning immediately after.
                // At 12-wide the analysis exhausts the tenant's rate limit, causing 120s Retry-After
                // waits when the first prep tasks try to provision Azure containers.
                // Versions: Off (maxVersions == 1) → the version list would be sliced to the current
                // version anyway, so skip the /versions sub-request per file (halves the Graph calls).
                var metaCache = await spService.FetchMetadataAndVersionCacheAsync(
                    groupTasks.Select(t => (t.job.SourceDriveId, t.job.SourceItemId)).ToList(),
                    maxConcurrency: 6, progress: sizingProgress,
                    includeVersions: maxVersions != 1, ct: cancellationToken);

                // Any files still missing from the cache after its retry rounds get version-counted as 1
                // for batching, but the producer re-fetches their real versions at download time — a
                // mismatch that could push a batch over the entry ceiling. Surface the count so it's never
                // silent; if non-zero on a failing run, that's the lead to chase.
                int cacheMisses = groupTasks.Count(t => !metaCache.ContainsKey(t.job.SourceItemId));
                if (cacheMisses > 0)
                    activityLog?.Report(Loc.T("Svc_Mig_FileSMissingMetadata", cacheMisses));

                // Cross-tenant: the package names every author and editor, but the import never says who among
                // them does not exist in the target. Check them now so the report can list them.
                await CheckPackageUsersAsync(metaCache, targetSiteUrl, activityLog, cancellationToken);

                int VersionsOf((CopyJob job, CopyResult result) t)
                {
                    if (!metaCache.TryGetValue(t.job.SourceItemId, out var c)) return 1;
                    int raw = Math.Max(1, c.Versions?.Count ?? 1);
                    return maxVersions > 0 ? Math.Min(raw, maxVersions) : raw;
                }

                long BytesOf((CopyJob job, CopyResult result) t)
                {
                    // Cache miss (metadata fetch failed under throttling) → fall back to the size the
                    // scan walk captured, NOT 0: with 0 the byte budget can't see multi-GB files, so a
                    // throttled run packed batches of them unbounded (2026-07-18: 44 GB heap).
                    if (!metaCache.TryGetValue(t.job.SourceItemId, out var c)) return t.job.SourceSize ?? 0;
                    long current = c.Metadata.Size ?? t.job.SourceSize ?? 0;
                    if (c.Versions == null) return current;
                    var counted = maxVersions > 0 ? c.Versions.TakeLast(maxVersions) : c.Versions;
                    long total = 0;
                    foreach (var v in counted) total += v.Size ?? current;
                    return Math.Max(total, current);
                }

                // Warm-up ramp: the first two batches are deliberately tiny so the FIRST SharePoint
                // import fires within a few minutes — an early, unambiguous confirmation that the
                // import half of the pipeline works, on every run — then the caps grow to full size
                // for efficiency. This is permanent and self-limiting: it only shrinks batches 0 and
                // 1, so the worst-case cost on any library is two extra small job submissions, while
                // the fast-feedback benefit applies universally. (Motivation: 2026-07-18, a run went
                // 2+ hours with zero completed imports because the first full-size batch of multi-GB
                // scans hadn't finished packaging — no signal at all that import even functioned.)
                // Only items and bytes ramp; the version cap stays at its hard SPMI ceiling (a tiny
                // batch can't approach it anyway). A single file larger than a ramp byte cap still
                // forms its own batch via the Count > 0 guard below, so oversized files never stall.
                (int items, long bytes) CapsForBatch(int index) => index switch
                {
                    0 => (8,  512L * 1024 * 1024),          // ~1-2 scans, or 8 small files → import in minutes
                    1 => (32, 1L * 1024 * 1024 * 1024),     // medium step before full size
                    _ => (MaxItemsPerJob, MaxBytesPerJob),  // steady state
                };

                var batches      = new List<List<(CopyJob job, CopyResult result)>>();
                var currentBatch = new List<(CopyJob job, CopyResult result)>();
                int  currentVersions = 0;
                long currentBytes    = 0;
                foreach (var t in groupTasks)
                {
                    int  v = VersionsOf(t);
                    long b = BytesOf(t);
                    // Caps for the batch currently being filled (batches.Count is its index).
                    var (itemCap, byteCap) = CapsForBatch(batches.Count);
                    if (currentBatch.Count > 0 &&
                        (currentVersions + v > MaxVersionsPerJob || currentBatch.Count >= itemCap
                         || currentBytes + b > byteCap))
                    {
                        batches.Add(currentBatch);
                        currentBatch = [];
                        currentVersions = 0;
                        currentBytes    = 0;
                    }
                    currentBatch.Add(t);
                    currentVersions += v;
                    currentBytes    += b;
                }
                if (currentBatch.Count > 0) batches.Add(currentBatch);

                // Pipeline: a single prep producer (download → encrypt → upload blobs + manifest) feeds
                // a bounded channel; import workers drain it. Prep always overlaps imports, hiding
                // app-side prep time behind SharePoint import time.
                //
                // ── CONCURRENT IMPORTS ────────────────────────────────────────────────────────────
                // Concurrent import jobs DO work (the earlier "concurrency fails" result was confounded
                // by pre-version-aware batching). Measured: 2 and 4 give the SAME wall-clock (4 slightly
                // slower), so ~2 is the practical sweet spot. WHY 4 doesn't help is UNDETERMINED — either
                // SharePoint's active-processing limit (~2 jobs, queueing the rest) OR our SINGLE
                // sequential prep producer (one pipeline can't package fast enough to feed >2 imports).
                // To tell them apart, watch the activity log at =4: if ~4 jobs import concurrently it's
                // prep-bound (→ multiple prep producers would help); if only ~2 progress it's SP-bound.
                //
                // Raised 3 → 8 (2026-07-20): on a throttle-slow tenant a batch's downloads finish except
                // for one big file trickling in at ~1 MB/s, so the batch spends minutes with a SINGLE
                // download in flight. With only 3 prep workers, when all three are on such tails the
                // global 16-slot download controller sits ~13 lanes idle and later batches never start —
                // the dominant wasted time observed 2026-07-20 (a 730 MB deck downloading alone for 10+
                // min while nothing else moved). More prep workers feed those idle lanes from later
                // batches. This does NOT raise peak load: total concurrent downloads are still capped by
                // the shared downloadController (maxParallel) and total in-flight bytes by the memory
                // budget — it just keeps the existing 16 lanes fed. Import concurrency (below) and the
                // prep channel bound are unchanged, so SP-side import behavior and SAS-token exposure are
                // unaffected. Bounded by maxParallel so a low slider can't spawn more prep than lanes.
                int MaxConcurrentPrep = Math.Min(maxParallel, 8);
                // 4 balances the structural limits: SPMI imports run server-side (a held job costs
                // this app only a 2-30s polling loop), so extra slots exist to keep SharePoint's
                // queue fed with zero idle gap between batches — but SP processes only ~2 jobs per
                // site collection at once (queueing the rest), the prep producer is 3-wide so more
                // than ~4 imports can't be fed continuously anyway, and higher values (6+) have
                // shown SP-side "Operation canceled" soft-aborts plus a bigger blast radius when a
                // conflict abort forces a batch retry. Earlier 2-vs-4 wall-clock measurements were
                // confounded by other since-fixed issues; re-measure before changing.
                const int MaxConcurrentImports = 4;

                // isRetryPass omits the preflight counter/progress reporting — those already counted
                // this batch's files once during the original pass, and re-counting on a post-conflict
                // retry would overshoot the run's total and skew the progress bar. It also withholds
                // the prebuilt existing-file snapshot: the aborted first attempt imported files before
                // dying, and that snapshot predates them, so a retry reusing it re-inserts those files
                // and conflicts all over again (observed 2026-07-02 17:04 run — the retry's errors were
                // files attempt 1 had just imported). A null snapshot makes PrepareBatchAsync re-list
                // the target folders fresh (Graph + REST merged).
                Task<PreparedBatch> PrepTasks(
                    IList<(CopyJob job, CopyResult result)> tasks, string label, bool isRetryPass = false) => PrepareBatchAsync(
                    tasks, overwriteMode, maxVersions, maxParallel,
                    targetSiteUrl, webId, webRelUrl, siteId,
                    libraryServerRelUrl, listId, libraryTitle, cancellationToken,
                    copyCustomColumns, columnMappings, bulkFieldCache,
                    isRetryPass ? null : preflightCounter, preflightTotal, isRetryPass ? null : preflightProgress,
                    sharedFolderIdCache, isRetryPass ? null : sharedExistingByFolder,
                    batchLabel: label,
                    activityLog: activityLog,
                    onFilePacked: onFilePacked,
                    downloadController: downloadController,
                    largeFileGate: largeFileGate,
                    uploadController: uploadController,
                    reapplyFolderMetadata: reapplyFolderMetadata,
                    memoryBudget: memoryBudget,
                    folderUniqueIdCache: sharedFolderUniqueIdCache,
                    folderMetadata: folderMetadata,
                    metaCache: metaCache);

                Task<PreparedBatch> Prep(int idx) =>
                    PrepTasks(batches[idx], batches.Count > 1 ? $"{idx + 1}/{batches.Count}" : "");

                // Re-runs a batch once after SharePoint aborts the whole job over "already exists"
                // conflicts. SPMI cancels the ENTIRE job once ~100 items conflict — but it KEEPS the
                // files it already imported, and every other valid file is discarded as collateral
                // (observed 2026-07-02: 246-file batch, 100 reported conflicts, 0-of-246 credited).
                // Deletes the specific conflicting targets (with verification + re-delete for orphaned
                // rows), resets the batch back to Copying, and re-submits once; the retry's fresh
                // pre-flight listing also catches whatever attempt 1 imported before dying. A second
                // fatal abort is left as a genuine failure rather than retried again.
                async Task RetryBatchAfterConflictAsync(
                    PreparedBatch prepared, List<(CopyJob job, CopyResult result)> conflicts)
                {
                    var rpfx = string.IsNullOrEmpty(prepared.BatchLabel) ? "" : $"[{prepared.BatchLabel}] ";

                    // Skip mode: "already exists" is exactly what Skip means — the conflicting files
                    // are Skipped (not Failed, and nothing is deleted), and the collateral valid files
                    // SPMI discarded with the abort get one retry. The retry's fresh pre-flight
                    // re-skips whatever exists (including files attempt 1 imported before dying).
                    if (overwriteMode == OverwriteMode.Skip)
                    {
                        activityLog?.Report(
                            Loc.T("Svc_Mig_SharePointAbortedTheBatch", rpfx, conflicts.Count, (conflicts.Count == 1 ? "" : "s")));
                        var conflictSet = new HashSet<CopyResult>(conflicts.Select(c => c.result));
                        foreach (var (_, result) in prepared.FileTasks)
                        {
                            if (conflictSet.Contains(result))
                            {
                                result.Status       = CopyStatus.Skipped;
                                result.ErrorMessage = Loc.T("VM_AlreadyExists");
                            }
                            else if (result.Status == CopyStatus.Failed)
                            {
                                result.Status       = CopyStatus.Copying;
                                result.ErrorMessage = null;
                            }
                        }
                        if (!prepared.FileTasks.Any(t => t.result.Status == CopyStatus.Copying)) return;
                        var retriedSkip = await PrepTasks(prepared.FileTasks, prepared.BatchLabel, isRetryPass: true);
                        await SubmitAndPollBatchAsync(retriedSkip, webId, targetSiteUrl, activityLog, cancellationToken);
                        return;
                    }

                    activityLog?.Report(
                        Loc.T("Svc_Mig_SharePointAbortedTheBatch2", rpfx, conflicts.Count, (conflicts.Count == 1 ? "" : "s")));

                    var stillBlocked = new HashSet<CopyResult>();
                    var blockedLock  = new object();
                    int clearedCount = 0, blockedCount = 0, keptCount = 0;
                    await Parallel.ForEachAsync(conflicts,
                        new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                        async (conflict, ct) =>
                    {
                        var (job, result) = conflict;
                        var subPath = job.TargetSubFolderPath ?? string.Empty;
                        var fileServerRelUrl = string.IsNullOrEmpty(subPath)
                            ? $"{libraryServerRelUrl}/{job.SourceName}"
                            : $"{libraryServerRelUrl}/{subPath}/{job.SourceName}";

                        string? failReason = null;
                        string? deleteTrace = null;
                        bool ok;
                        try
                        {
                            // If-newer: a conflict only proves a target EXISTS, not that the source is
                            // newer — the pre-flight listing can miss a file (a leftover row from an
                            // earlier aborted import, or listing lag), in which case its date check never
                            // ran. Check now; never purge a target that is already as new as the source.
                            if (overwriteMode == OverwriteMode.IfNewer && await TargetIsUpToDateAsync(job, subPath))
                            {
                                result.Status       = CopyStatus.Skipped;
                                result.ErrorMessage = CopyResult.UpToDate;
                                Interlocked.Increment(ref keptCount);
                                return;
                            }

                            ok = await spService.PermanentlyDeleteFileAsync(
                                targetSiteUrl, fileServerRelUrl, r => failReason = r, t => deleteTrace = t, ct);
                            if (ok)
                            {
                                // Confirm it's ACTUALLY gone before trusting the recycle/purge HTTP status —
                                // and if the URL still resolves, DELETE AGAIN. Observed 2026-07-02 17:09:
                                // recycle+purge reported success on 100 conflicts yet all 100 still resolved
                                // ("cleared 0/100"), consistent with a second row surviving at the same URL
                                // (aborted SPMI imports leave orphaned rows alongside the list item). A second
                                // delete pass finds no list item, so recycleObject fails over to deleteObject,
                                // which removes rows at the AllDocs level — the one path the first pass never
                                // took while the recycle succeeded.
                                for (int v = 0; ; v++)
                                {
                                    if ((await spService.GetFileExistenceAsync(targetSiteUrl, fileServerRelUrl, ct)).State == SharePointService.FileExistence.NotFound) break;
                                    if (v >= 2) { ok = false; failReason ??= "still resolves after delete+verify"; break; }
                                    await spService.PermanentlyDeleteFileAsync(
                                        targetSiteUrl, fileServerRelUrl, r => failReason = r, t => deleteTrace = t, ct);
                                    await Task.Delay(TimeSpan.FromSeconds(3 * (v + 1)), ct);
                                }
                            }
                        }
                        catch (Exception ex) when (ex is not OperationCanceledException)
                        {
                            // Every sibling call in this method (PermanentlyDeleteFileAsync itself,
                            // GetFileUniqueIdAsync) is otherwise unguarded here — an unexpected exception
                            // (throttle retries exhausted, transient network failure) used to escape this
                            // Parallel.ForEachAsync entirely, aborting the WHOLE retry pass for every other
                            // conflict in the batch instead of just this one file (B7). Treat it the same
                            // as a delete failure: this file stays blocked, everything else still gets tried.
                            ok = false;
                            failReason ??= ex.Message;
                        }

                        if (ok) { prepared.RemovedTargets.Add(result); Interlocked.Increment(ref clearedCount); return; }
                        int nowBlocked;
                        lock (blockedLock)
                        {
                            nowBlocked = ++blockedCount;
                            stillBlocked.Add(result);
                        }
                        if (nowBlocked <= 5)
                            activityLog?.Report("  " + Loc.T("Svc_Mig_DeleteFailedTrace", rpfx, failReason ?? "unknown", deleteTrace ?? "n/a", fileServerRelUrl));
                        else if (nowBlocked == 6)
                            activityLog?.Report("  " + Loc.T("Svc_Mig_MoreStillBlockedConflicts", rpfx));
                    });
                    activityLog?.Report("  " + Loc.T("Svc_Mig_ClearedConflictingFileS", rpfx, clearedCount, conflicts.Count) +
                        (keptCount > 0 ? Loc.T("Svc_Mig_KeptUpToDate", keptCount) : "") +
                        (blockedCount > 0 ? Loc.T("Svc_Mig_StillBlocked", blockedCount) : ""));

                    foreach (var (_, result) in prepared.FileTasks)
                    {
                        if (stillBlocked.Contains(result))
                        {
                            result.Status       = CopyStatus.Failed;
                            result.ErrorMessage = Loc.T("Svc_Mig_CouldNotRemoveThe");
                            continue;
                        }
                        // Only files the abort failed go back to Copying. Skipped results (IfNewer's
                        // "Up to date" decisions from the first pass) must survive the retry — resetting
                        // them forced the fresh pre-flight to re-evaluate (and, pre-tolerance-fix,
                        // sub-second skew could convert a former Skip into a full delete+re-copy).
                        if (result.Status == CopyStatus.Failed)
                        {
                            result.Status       = CopyStatus.Copying;
                            result.ErrorMessage = null;
                        }
                    }

                    if (!prepared.FileTasks.Any(t => t.result.Status == CopyStatus.Copying))
                    {
                        activityLog?.Report(Loc.T("Svc_Mig_RetrySkippedEveryConflicting", rpfx));
                        return;
                    }

                    var retried = await PrepTasks(prepared.FileTasks, prepared.BatchLabel, isRetryPass: true);
                    // The targets removed by the first attempt and just above are still gone if this one fails too.
                    foreach (var removed in prepared.RemovedTargets) retried.RemovedTargets.Add(removed);
                    await SubmitAndPollBatchAsync(retried, webId, targetSiteUrl, activityLog, cancellationToken);
                }

                // Connect throttle → download-slot step-down now that downloads are about to begin.
                // Analysis throttles (above) are isolated; only download-phase throttles shrink the
                // gate. Unsubscribed per-iteration (finally below): subscribing here but removing
                // only once in the method's outer finally leaked one handler per additional target
                // library, and left group 1's download handler attached during group 2's analysis.
                spService.Throttled += onMigrationThrottle;
                try
                {

                // Bounded so prep runs at most MaxConcurrentImports+1 batches ahead — keeps memory and
                // the per-batch SAS tokens bounded (a prepared batch is just blobs-in-Azure + refs).
                var prepChannel = Channel.CreateBounded<PreparedBatch>(
                    new BoundedChannelOptions(MaxConcurrentImports + 1) { FullMode = BoundedChannelFullMode.Wait });

                // Distinct from the caller's cancellationToken: this one is cancelled ONLY when the
                // producer or an import worker faults, so the OTHER side's blocking channel wait
                // (WriteAsync on a full channel, ReadAllAsync on an empty one) unblocks immediately
                // instead of hanging forever after this method's `using` gates/budget get disposed
                // out from under it on unwind (B7 — previously `await Task.WhenAll(importWorkers)`
                // throwing skipped `await prepProducer` entirely, leaving it running undetected).
                using var pipelineFaultCts = new CancellationTokenSource();
                using var pipelineCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, pipelineFaultCts.Token);
                var pipelineCt = pipelineCts.Token;

                // Producer: prepare batches sequentially (downloads already share the global gate) and
                // hand each off to the import workers.
                var prepProducer = Task.Run(async () =>
                {
                    try
                    {
                        await Parallel.ForEachAsync(
                            Enumerable.Range(0, batches.Count),
                            new ParallelOptions { MaxDegreeOfParallelism = MaxConcurrentPrep, CancellationToken = pipelineCt },
                            async (idx, ct) =>
                            {
                                var prepared = await Prep(idx);
                                await prepChannel.Writer.WriteAsync(prepared, ct);
                            });
                    }
                    finally { prepChannel.Writer.Complete(); }
                }, cancellationToken);

                // Import workers: each pulls a prepared batch and runs its SP import to completion.
                // With MaxConcurrentImports=1 this is strict sequential import (the proven path).
                var importWorkers = Enumerable.Range(0, MaxConcurrentImports).Select(_ => Task.Run(async () =>
                {
                    await foreach (var prepared in prepChannel.Reader.ReadAllAsync(pipelineCt))
                    {
                        var conflicts = await SubmitAndPollBatchAsync(prepared, webId, targetSiteUrl, activityLog, cancellationToken);
                        if (conflicts.Count > 0)
                        {
                            try { await RetryBatchAfterConflictAsync(prepared, conflicts); }
                            catch (Exception ex)
                            {
                                // Stopped or failed between the removal and the second import: these rows must say their old file is gone.
                                var stopped = ex is OperationCanceledException && cancellationToken.IsCancellationRequested;
                                foreach (var (_, result) in prepared.FileTasks.Where(t => t.result.Status == CopyStatus.Copying))
                                {
                                    result.Status       = stopped ? CopyStatus.Cancelled : CopyStatus.Failed;
                                    result.ErrorMessage = stopped ? Loc.T("Svc_Cancelled") : ex.Message;
                                }
                                prepared.HandedOver = false;
                                AnnotateRemovedTargets(prepared);
                                throw;
                            }
                        }
                    }
                }, cancellationToken)).ToArray();

                var pipelineTasks = importWorkers.Append(prepProducer).ToArray();
                try
                {
                    // The first task that fails releases the others at once.  WhenAll alone waits for ALL of them, and the producer would
                    // wait forever on a full channel once the import workers are gone.
                    var running = pipelineTasks.ToList();
                    while (running.Count > 0)
                    {
                        var finished = await Task.WhenAny(running);
                        running.Remove(finished);
                        if (!finished.IsCompletedSuccessfully) pipelineFaultCts.Cancel();
                    }
                    await Task.WhenAll(pipelineTasks);
                }
                catch
                {
                    // Unblock whichever side didn't fault first (see pipelineFaultCts above), then
                    // observe every task individually so none of them becomes an unobserved-task-
                    // exception once this method's scope disposes the gates/budget they still hold —
                    // the real failure is rethrown below regardless of what the observation finds.
                    pipelineFaultCts.Cancel();
                    foreach (var t in pipelineTasks)
                    {
                        try { await t; } catch { /* observed; real failure rethrown below */ }
                    }
                    throw;
                }

                }
                finally
                {
                    spService.Throttled -= onMigrationThrottle;
                }

                // Post-import correction (see CorrectFolderMetadataAsync/CorrectProgIdAsync above):
                // SPMI's <Folder> element doesn't honor Author/ModifiedBy or (likely) ProgId, so
                // both are patched via REST after the imports complete.
                await CorrectFolderMetadataAsync();
                await CorrectProgIdAsync();
                }
                // A request that timed out also arrives as a cancellation although nobody canceled: that fails this library only.
                catch (Exception groupEx) when (!(groupEx is OperationCanceledException && cancellationToken.IsCancellationRequested))
                {
                    var groupError = groupEx is OperationCanceledException ? Loc.T("Svc_Mig_RequestTimedOut") : groupEx.Message;
                    activityLog?.Report(Loc.T("Svc_Mig_LibraryGroupFailed", groupError));
                    foreach (var (_, result) in groupTasks.Where(t => t.result.Status == CopyStatus.Copying))
                    {
                        result.Status       = CopyStatus.Failed;
                        result.ErrorMessage = groupError;
                    }
                }
            }
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                // Cancelled, not Failed: this item was still Copying (never actually attempted)
                // when the run stopped — see CopyStatus.Cancelled.
                result.Status       = CopyStatus.Cancelled;
                result.ErrorMessage = Loc.T("Svc_Cancelled");
            }
        }
        catch (Exception ex)
        {
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                result.Status       = CopyStatus.Failed;
                result.ErrorMessage = ex.Message;
            }
        }
        finally
        {
            spService.Throttled -= onMigrationThrottle;
            if (onThrottleLog != null) spService.Throttled -= onThrottleLog;
            heartbeatCts.Cancel();
            try { await heartbeatTask; } catch (OperationCanceledException) { }
        }
    }

    // A 4xx the server will give again (access denied, not found, gone, bad request) — retrying only burns time. 401 (an
    // expired token), 408 and 429 can clear and stay retriable.
    private static bool IsPermanentHttpError(System.Net.Http.HttpRequestException ex) =>
        ex.StatusCode is { } sc && (int)sc is >= 400 and < 500 && sc is not (System.Net.HttpStatusCode.Unauthorized
            or System.Net.HttpStatusCode.RequestTimeout or System.Net.HttpStatusCode.TooManyRequests);

    private async Task RunHeartbeatAsync(IProgress<string> activityLog, CancellationToken ct)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(30));
        while (await timer.WaitForNextTickAsync(ct))
            activityLog.Report(ProcessDiagnostics.Snapshot() + InFlightDownloadSummary());
    }

    // Forces a blocking gen-2 collection with LOH compaction, at most once per minute across all
    // concurrent batches. Called at batch boundaries (a natural lull, and right after a batch's
    // buffers die). The blocking pause runs on a worker thread and costs well under a second even
    // at multi-GB heaps — trivial next to batch import times, and far cheaper than the paging and
    // GC thrash a 15 GB fragmented floor causes on a 32 GB machine.
    private static long _lastLohCompactTicks;
    private static void CompactLargeObjectHeap()
    {
        long now  = DateTime.UtcNow.Ticks;
        long last = Interlocked.Read(ref _lastLohCompactTicks);
        if (now - last < TimeSpan.FromSeconds(60).Ticks) return;
        if (Interlocked.CompareExchange(ref _lastLohCompactTicks, now, last) != last) return;

        System.Runtime.GCSettings.LargeObjectHeapCompactionMode =
            System.Runtime.GCLargeObjectHeapCompactionMode.CompactOnce;
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
    }

    // A batch whose blobs + manifest have been uploaded and is ready to import. Carries only
    // references (URIs + key); the file payloads live in Azure, so a staged batch is cheap to hold
    // while a previous batch is still importing.
    private sealed record PreparedBatch(
        string BatchLabel,
        IList<(CopyJob job, CopyResult result)> FileTasks,
        int CopyingCount,
        string DataUri,
        string MetadataUri,
        byte[] EncryptionKey,
        // Maps each manifest list-item GUID → its CopyResult, so a per-item SP import error
        // ("Missing file info for list item with id <guid>") can be attributed to the exact file
        // and marked Failed — instead of blanket-marking the whole batch Success.
        IReadOnlyDictionary<string, CopyResult> ListItemMap,
        // The last steps before the import: delete the targets being replaced, then build and upload the manifest. They run right before
        // the import and not while the batch waits in the queue: a run stopped in between used to lose the targets of every waiting batch.
        Func<Task>? FinishAsync = null)
    {
        // Files whose existing target was permanently deleted for this batch (Overwrite / If newer). If the import then fails,
        // those rows must say the previous target is gone (see AnnotateRemovedTargets).
        public System.Collections.Concurrent.ConcurrentBag<CopyResult> RemovedTargets { get; init; } = new();
        // True once SharePoint has accepted the import: a run stopped after that may still be finished by SharePoint.
        public bool HandedOver { get; set; }
    }

    // Merges Graph's folder listing with the SP REST view of the same folder. SPMI's duplicate
    // check runs against SharePoint's internal file table, which can hold rows Graph doesn't
    // return (files landed by a previous SPMI job that fatal-aborted mid-import). A pre-flight
    // that trusts Graph alone reports those folders as empty, skips the deletes, and every such
    // file then bounces off the import with "already exists" (observed 2026-07-02, 100+ per
    // batch). REST-only names carry an empty ItemId — nothing downstream reads ItemId; the
    // Overwrite/IfNewer branches delete by server-relative URL and Skip matches by name.
    private async Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>
        FetchTargetFolderSnapshotAsync(string driveId, string folderId, string siteUrl, string folderServerRelUrl)
    {
        var graphTask = spService.FetchFolderItemsAsync(driveId, folderId);
        var restTask  = spService.FetchFolderFileNamesRestAsync(siteUrl, folderServerRelUrl);
        await Task.WhenAll(graphTask, restTask);
        var merged = graphTask.Result;
        foreach (var (name, modified) in restTask.Result)
            if (!merged.ContainsKey(name))
                merged[name] = (string.Empty, modified);
        return merged;
    }

    // Phase 1 of a batch: provision containers, pre-flight, download → encrypt → upload blobs, and
    // upload the manifest. Does NOT submit the import job, so this can safely run (for batch N+1)
    // while a previous batch (N) is still importing — only the import itself must be serialized.
    private async Task<PreparedBatch> PrepareBatchAsync(
        IList<(CopyJob job, CopyResult result)> fileTasks,
        OverwriteMode overwriteMode,
        int maxVersions,
        int maxParallel,
        string targetSiteUrl,
        string webId,
        string webRelUrl,
        string siteId,
        string libraryServerRelUrl,
        string listId,
        string libraryTitle,
        CancellationToken cancellationToken,
        bool copyCustomColumns = false,
        List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        int[]? preflightCounter = null,
        int preflightTotal = 0,
        IProgress<(int, int)>? preflightProgress = null,
        Dictionary<string, string>? folderIdCache = null,
        System.Collections.Concurrent.ConcurrentDictionary<
            string, Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>? prebuiltExistingByFolder = null,
        string batchLabel = "",
        IProgress<string>? activityLog = null,
        IProgress<long>? onFilePacked = null,
        AdaptiveParallelismController? downloadController = null,
        SemaphoreSlim? largeFileGate = null,
        AdaptiveParallelismController? uploadController = null,
        bool reapplyFolderMetadata = true,
        TransferMemoryBudget? memoryBudget = null,
        IReadOnlyDictionary<string, (FileMetadata Metadata, List<Microsoft.Graph.Models.DriveItemVersion>? Versions)>? metaCache = null,
        System.Collections.Concurrent.ConcurrentDictionary<string, string>? folderUniqueIdCache = null,
        IReadOnlyDictionary<string, FileMetadata>? folderMetadata = null)
    {
        var pfx = string.IsNullOrEmpty(batchLabel) ? "" : $"[{batchLabel}] ";
        // Files whose existing target was permanently deleted for an overwrite (see FinishAsync below).
        var removedTargets = new System.Collections.Concurrent.ConcurrentBag<CopyResult>();
        try
        {
            // Step 2: pre-flight — determine what needs copying (and delete stale targets for
            // Overwrite/IfNewer) BEFORE provisioning containers.  Containers are only needed when
            // we actually have files to upload; skipping this for all-skipped batches avoids
            // hundreds of Azure provisioning calls in large "copy-if-newer" runs.
            //
            // Step 2a: use the pre-built folder ID cache passed in from ExecuteAsync, which already
            // created all subfolders (at MaxDegree=4 with segment-cache conflict resolution) and captured
            // the resulting item IDs. This eliminates redundant per-batch folder resolution.
            folderIdCache ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                { [string.Empty] = fileTasks[0].job.TargetParentItemId };

            // Step 2b: get the existing-file listing per target folder.
            // Reuse the pre-built snapshot from ExecuteAsync when available — eliminates redundant
            // per-batch Graph calls when multiple SPMI batches run in parallel.
            System.Collections.Concurrent.ConcurrentDictionary<
                string, Dictionary<string, (string ItemId, DateTimeOffset? Modified)>> existingByFolder;
            if (prebuiltExistingByFolder != null)
            {
                existingByFolder = prebuiltExistingByFolder;
            }
            else
            {
                existingByFolder = new System.Collections.Concurrent.ConcurrentDictionary<
                    string, Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>(
                    StringComparer.OrdinalIgnoreCase);
                await Parallel.ForEachAsync(folderIdCache,
                    new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                    async (kvp, ct) =>
                    {
                        // Graph + SP REST merged (see FetchTargetFolderSnapshotAsync). Also the path
                        // taken by a post-abort retry (prebuilt snapshot deliberately withheld): the
                        // aborted job imported files before dying, so the retry MUST re-list or it
                        // re-inserts those files and conflicts all over again.
                        var folderRelUrl = string.IsNullOrEmpty(kvp.Key)
                            ? libraryServerRelUrl
                            : $"{libraryServerRelUrl}/{kvp.Key}";
                        existingByFolder[kvp.Key] = await FetchTargetFolderSnapshotAsync(
                            fileTasks[0].job.TargetDriveId, kvp.Value, targetSiteUrl, folderRelUrl);
                    });
            }

            // Step 2c: compare against cached folder contents; SP REST only for zombie detection.
            // Fast path: if every target folder is empty the check is trivially a no-op — all files
            // are new, so skip the per-file parallel scan and advance the preflight counter in bulk.
            var existingFileIds = new System.Collections.Concurrent.ConcurrentDictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            // Real (user-visible) target files that Overwrite / If-newer will replace. They are NOT
            // deleted here: deleting before the source was downloaded meant any later download,
            // size-limit, packaging or upload failure (or a cancel) left the file gone from BOTH
            // sides, and the delete is permanent (recycle bin purged too). The delete is deferred
            // until every blob for the file is uploaded — see "Deferred overwrite deletes" below.
            // (Zombie-blob purges stay immediate: those aren't real content and must go before import.)
            var deferredDeletes = new System.Collections.Concurrent.ConcurrentBag<(CopyResult result, string url)>();
            if (existingByFolder.Values.All(v => v.Count == 0))
            {
                if (preflightCounter != null)
                {
                    int done = Interlocked.Add(ref preflightCounter[0], fileTasks.Count);
                    preflightProgress?.Report((done, preflightTotal));
                }
            }
            else
            {
            await Parallel.ForEachAsync(fileTasks,
                new ParallelOptions { MaxDegreeOfParallelism = maxParallel, CancellationToken = cancellationToken },
                async (task, ct) =>
                {
                    var (job, result) = task;

                    // A task can arrive here already Failed (a post-abort retry keeps still-blocked
                    // conflicts Failed while re-running the rest of its batch). Deleting that task's
                    // target here would destroy the existing file with no re-import to replace it —
                    // only files actually being copied may have their targets cleared.
                    if (result.Status != CopyStatus.Copying)
                    {
                        if (preflightCounter != null)
                        {
                            int doneNow = Interlocked.Increment(ref preflightCounter[0]);
                            preflightProgress?.Report((doneNow, preflightTotal));
                        }
                        return;
                    }

                    var subPath          = job.TargetSubFolderPath ?? string.Empty;
                    var fileServerRelUrl = string.IsNullOrEmpty(subPath)
                        ? $"{libraryServerRelUrl}/{job.SourceName}"
                        : $"{libraryServerRelUrl}/{subPath}/{job.SourceName}";

                    // Marks the item Failed with a clear, actionable message instead of letting it fall
                    // through to SPMI, which would otherwise reject it with a confusing "already exists"
                    // error (blank modified-by/date — SPMI's own message template, not ours) once the
                    // stale target survives into the import.
                    void failDeleteConflict() {
                        result.Status       = CopyStatus.Failed;
                        result.ErrorMessage = Loc.T("Svc_Mig_CouldNotRemoveThe2");
                    }

                    // The file was not in the folder listing taken at the start, but something answers at its address. Only the leftover of an
                    // interrupted import (no list item) may be purged here; a real file that turned up since then is somebody's content and is
                    // treated exactly like a listed one. Guard: if the folder is empty, no earlier import ran here, so there are no leftovers.
                    async Task HandleUnlistedTargetAsync()
                    {
                        if (existingByFolder[subPath].Count == 0) return;
                        var (kind, targetDate) = await spService.GetTargetFileKindAsync(targetSiteUrl, fileServerRelUrl, ct);
                        switch (kind)
                        {
                            case SharePointService.TargetFileKind.NotFound:
                                break;
                            case SharePointService.TargetFileKind.NoItem:
                                if (!await spService.PermanentlyDeleteFileAsync(targetSiteUrl, fileServerRelUrl, ct: ct)) failDeleteConflict();
                                break;
                            case SharePointService.TargetFileKind.Item when overwriteMode == OverwriteMode.Skip:
                                result.Status = CopyStatus.Skipped;
                                break;
                            case SharePointService.TargetFileKind.Item when overwriteMode == OverwriteMode.IfNewer
                                    && targetDate is { } there
                                    && (job.SourceModified ?? (await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)).ModifiedDateTime) is { } here
                                    && TimestampComparer.IsUpToDate(here, there):
                                result.Status       = CopyStatus.Skipped;
                                result.ErrorMessage = CopyResult.UpToDate;
                                break;
                            case SharePointService.TargetFileKind.Item:
                                deferredDeletes.Add((result, fileServerRelUrl));
                                break;
                            default:
                                failDeleteConflict();
                                break;
                        }
                    }

                    if (overwriteMode == OverwriteMode.Overwrite)
                    {
                        if (existingByFolder[subPath].ContainsKey(job.SourceName))
                        {
                            // Real file: must be deleted before import so SPMI does a fresh INSERT.
                            // SPMI UPDATE (with existing GUID) appends imported versions to the
                            // existing version history instead of replacing it, causing duplication.
                            // The delete itself is deferred until the source content is safely uploaded.
                            deferredDeletes.Add((result, fileServerRelUrl));
                        }
                        else await HandleUnlistedTargetAsync();
                        if (result.Status == CopyStatus.Copying) existingFileIds[fileServerRelUrl] = null;
                    }
                    else if (overwriteMode == OverwriteMode.IfNewer)
                    {
                        if (existingByFolder[subPath].TryGetValue(job.SourceName, out var existing))
                        {
                            // Date sources in preference order: upfront metadata cache → the scan-captured
                            // date on the job → a per-file Graph call as last resort. VERIFIED (114k-file
                            // run, 2026-07-01): when throttling starved the metadata cache, this fallback
                            // made one live Graph call per file — 109k calls across 442 batches, hours of
                            // wall-clock. The scan-captured date makes the live call unreachable for any
                            // job built by the folder walk.
                            DateTimeOffset? srcModifiedDate;
                            if (metaCache != null && metaCache.TryGetValue(job.SourceItemId, out var ifNewerCached))
                                srcModifiedDate = ifNewerCached.Metadata.ModifiedDateTime;
                            else if (job.SourceModified != null)
                                srcModifiedDate = job.SourceModified;
                            else
                                srcModifiedDate = (await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)).ModifiedDateTime;
                            if (srcModifiedDate is { } srcModified && existing.Modified is { } targetModified &&
                                TimestampComparer.IsUpToDate(srcModified, targetModified))
                            {
                                result.Status       = CopyStatus.Skipped;
                                result.ErrorMessage = CopyResult.UpToDate;
                            }
                            else
                            {
                                // Source is newer — delete so SPMI does a fresh INSERT
                                // (same reasoning as overwrite mode, including the deferral).
                                deferredDeletes.Add((result, fileServerRelUrl));
                            }
                        }
                        else await HandleUnlistedTargetAsync();
                    }
                    else // Skip
                    {
                        if (existingByFolder[subPath].ContainsKey(job.SourceName))
                            result.Status = CopyStatus.Skipped;
                        else await HandleUnlistedTargetAsync();
                    }

                    if (preflightCounter != null)
                    {
                        int done = Interlocked.Increment(ref preflightCounter[0]);
                        preflightProgress?.Report((done, preflightTotal));
                    }
                });
            } // end else (non-empty folders)

            var copyingCount = fileTasks.Count(t => t.result.Status == CopyStatus.Copying);
            var skippedCount = fileTasks.Count - copyingCount;
            activityLog?.Report(Loc.T("Svc_Mig_PreFlightToCopy", pfx, copyingCount, skippedCount));

            if (copyingCount == 0)
            {
                activityLog?.Report(Loc.T("Svc_Mig_AllFilesAlreadyExist", pfx));
                return new PreparedBatch(batchLabel, fileTasks, 0, string.Empty, string.Empty, Array.Empty<byte>(),
                    new Dictionary<string, CopyResult>());
            }

            // Step 1: provision SP-provided encrypted containers — deferred until after preflight
            // so all-skipped batches never touch Azure at all.
            activityLog?.Report(Loc.T("Svc_Mig_ProvisioningAzureMigrationContainers", pfx));
            var (dataUri, metadataUri, encryptionKey) =
                await spService.ProvisionMigrationContainersAsync(targetSiteUrl);

            System.Diagnostics.Debug.WriteLine($"[Migration] encryptionKey length={encryptionKey.Length}");
            System.Diagnostics.Debug.WriteLine($"[Migration] dataUri prefix={dataUri[..Math.Min(dataUri.Length,80)]}");
            System.Diagnostics.Debug.WriteLine($"[Migration] metaUri prefix={metadataUri[..Math.Min(metadataUri.Length,80)]}");

            // Steps 3+4 interleaved: for each file — download versions, encrypt, upload its
            // blobs, then free the encrypted bytes. Uploading per file instead of buffering
            // the whole batch keeps peak memory at one file's versions rather than the
            // entire library (which OOMs on multi-GB copies).
            // NetworkTimeout extends the per-request timeout from the 60-second Azure default so
            // large files don't cancel mid-upload on slow connections. The retry settings make
            // Azure's OWN pipeline ride out transient mid-transfer connection drops (the "Error
            // while copying content to a stream" failures — a dropped TCP write, the upload-side
            // twin of the download connection resets) with exponential backoff before it gives up
            // and surfaces to our outer retry loop. Our outer loop then adds several more attempts;
            // together with the reduced upload concurrency below this is what keeps the upload
            // failure rate near zero on a flaky connection (2026-07-18: ~40% of files were failing
            // here because too many multi-GB uploads ran at once and saturated the upload path).
            var blobOptions = new BlobClientOptions();
            blobOptions.Retry.NetworkTimeout = TimeSpan.FromMinutes(30);
            blobOptions.Retry.MaxRetries     = 6;
            blobOptions.Retry.Mode           = Azure.Core.RetryMode.Exponential;
            blobOptions.Retry.Delay          = TimeSpan.FromSeconds(2);
            blobOptions.Retry.MaxDelay       = TimeSpan.FromSeconds(30);
            var dataClient = new BlobContainerClient(new Uri(dataUri), blobOptions);
            var builder    = new MigrationPackageBuilder(encryptionKey, spService.Identity);

            // parallelFileDownloads: how many files can queue simultaneously against the global
            // downloadController gate within one SPMI batch's Parallel.ForEachAsync.
            // versionParallelism=1: the global gate at maxParallel slots already controls total
            // concurrency. vp>1 multiplies Graph calls per slot and causes throttle cascades.
            int parallelFileDownloads = Math.Max(2, Math.Min(10, maxParallel));
            int versionParallelism    = 1;

            // Channel capacity = parallelFileDownloads + 2 so simultaneous chunk completions don't
            // immediately block the writers while the consumer is mid-encrypt.
            var pipe = Channel.CreateBounded<DownloadedFile>(
                new BoundedChannelOptions(parallelFileDownloads + 2) { FullMode = BoundedChannelFullMode.Wait });

            // Linked to cancellationToken (so real user cancellation is unchanged) but ALSO cancelled
            // if the consumer loop below throws for any other reason — otherwise producerTask can be
            // left blocked forever on pipe.Writer.WriteAsync (channel full, nobody reading anymore)
            // and never gets awaited, becoming an unobserved-task-exception once this batch's resources
            // are released (B7).
            using var batchFaultCts = new CancellationTokenSource();
            using var batchCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, batchFaultCts.Token);
            var batchCt = batchCts.Token;

            // For small batches log every file; for large ones log milestones only to avoid flooding the feed.
            bool verbosePerFile = copyingCount <= 20;
            int  milestoneStep  = Math.Max(1, copyingCount / 10);

            activityLog?.Report(Loc.T("Svc_Mig_DownloadingFilesConcurrentVersion", pfx, copyingCount, maxParallel, versionParallelism, (versionParallelism > 1 ? "s" : "")));

            // Files absent from the upfront cache (metadata fetch failed under throttling) that we copy
            // current-version-only to stay within the batch's entry budget. Reported in the batch summary.
            int currentOnlyMisses = 0;

            var producerTask = Task.Run(async () =>
            {
                try
                {
                    // Metadata + versions were fetched ONCE upfront into metaCache, so the producer makes
                    // ZERO Graph metadata calls here — only content downloads. This removes the per-batch
                    // $batch round-trips that were being silently throttled (Kiota retries the Retry-After
                    // invisibly), which stalled a batch's last chunk and starved the import workers.
                    var copyingTasks = fileTasks.Where(t => t.result.Status == CopyStatus.Copying).ToList();

                    await Parallel.ForEachAsync(copyingTasks,
                        new ParallelOptions { MaxDegreeOfParallelism = parallelFileDownloads, CancellationToken = batchCt },
                        async (taskPair, ct) =>
                        {
                            var (job, result) = taskPair;
                            if (result.Status != CopyStatus.Copying) return;

                            var subPath = job.TargetSubFolderPath ?? string.Empty;
                            var fileServerRelUrl = string.IsNullOrEmpty(subPath)
                                ? $"{libraryServerRelUrl}/{job.SourceName}"
                                : $"{libraryServerRelUrl}/{subPath}/{job.SourceName}";
                            existingFileIds.TryGetValue(fileServerRelUrl, out var existingFileId);

                            // Pull metadata/versions from the upfront cache. Single-version files cached
                            // their Versions as null → synthesize the current-version entry here.
                            // CACHE MISS GUARD: batching counted a missing file as 1 version, so we MUST
                            // emit only its current version — otherwise its (uncounted) extra versions would
                            // push the batch past the SPMI entry ceiling and fail the whole import. So a
                            // miss also gets a synthetic single-version entry (current-only); metadata is
                            // left null and fetched individually in DownloadFileDataAsync. This is lossless
                            // for single-version data; for a throttle-missed multi-version file it copies
                            // current-only (counted below and surfaced in the batch summary).
                            FileMetadata? cachedMeta = null;
                            List<Microsoft.Graph.Models.DriveItemVersion>? cachedVersions;
                            if (metaCache != null && metaCache.TryGetValue(job.SourceItemId, out var cached))
                            {
                                cachedMeta     = cached.Metadata;
                                cachedVersions = cached.Versions
                                    ?? new List<Microsoft.Graph.Models.DriveItemVersion> { new Microsoft.Graph.Models.DriveItemVersion() };
                            }
                            else
                            {
                                cachedVersions = new List<Microsoft.Graph.Models.DriveItemVersion> { new Microsoft.Graph.Models.DriveItemVersion() };
                                Interlocked.Increment(ref currentOnlyMisses);
                            }

                            // A version at or above LargeFileThresholdBytes streams through temp files
                            // (see CreateSpillFile), so there is no longer a 2 GiB ceiling here. A version
                            // whose size is NOT known up front still downloads into a MemoryStream and,
                            // past int.MaxValue, fails with the "version larger than 2 GB" message below.
                            // knownFileBytes falls back to the scan-captured size for cache-miss files —
                            // with the old 0 fallback a throttled run's misses bypassed the large-file
                            // gate below, so 16 multi-GB files buffered concurrently
                            // (2026-07-18: 44 GB heap, connection-reset storms, mass failures).
                            long knownFileBytes = cachedMeta?.Size ?? job.SourceSize ?? 0;

                            // Oversized files (multi-GB genomics/microscopy files etc.) get an extra gate on
                            // top of the normal download slot: each one holds its full content in memory
                            // twice (raw + AES-encrypted) until upload completes, so only a couple may be
                            // in flight at once regardless of maxParallel — acquired BEFORE the general
                            // slot so a large file waiting on this gate doesn't tie up a slot small files
                            // could otherwise use.
                            // Gate on the file's TOTAL bytes across all versions, not just the current
                            // version: all versions download concurrently and are held (raw + encrypted)
                            // until upload — a small current version with gigabytes of history is exactly
                            // the OOM class this gate exists for.
                            long totalVersionBytes = 0;
                            if (cachedVersions != null)
                                foreach (var v in cachedVersions)
                                    totalVersionBytes += v.Size ?? knownFileBytes;
                            // A file whose size is genuinely unknown (cache miss AND built outside the
                            // scan walk) is gated as large: the safe assumption costs at worst a little
                            // queueing; the unsafe one is the OOM class this gate exists for.
                            bool sizeUnknown = cachedMeta?.Size == null && job.SourceSize == null;
                            bool isLargeFile = sizeUnknown ||
                                Math.Max(knownFileBytes, totalVersionBytes) >= LargeFileThresholdBytes;
                            // Everything acquired below is released on ANY exit: a wait that throws (the batch's own fault token cancelling it
                            // while other batches go on) used to leave the large-file slot and/or the byte reservation held for good, so later
                            // large files waited on slots nobody would ever release.
                            bool largeHeld = false; long budgetHeld = 0, budgetCharge = 0;
                            try
                            {
                                if (isLargeFile && largeFileGate != null)
                                {
                                    await largeFileGate.WaitAsync(ct);
                                    largeHeld = true;
                                }

                                // Reserve the file's slice of the global byte budget BEFORE taking a
                                // download slot — waiting on memory while holding a slot would idle the
                                // slot for every other file. Charge ≈ 2× the payload (raw + encrypted
                                // copies coexist from encrypt until upload completes); unknown sizes
                                // charge the large-file threshold as a conservative nominal.
                                budgetCharge = 0;
                                if (memoryBudget != null)
                                {
                                    // Versions that stream through temp files cost only transfer buffers;
                                    // everything else is held in memory (raw + encrypted copy → 2×).
                                    long inMemoryBytes = 0;
                                    int  spilledVersions = 0;
                                    if (cachedVersions != null)
                                        foreach (var v in cachedVersions)
                                        {
                                            long versionBytes = v.Size ?? knownFileBytes;
                                            if (versionBytes >= LargeFileThresholdBytes) spilledVersions++;
                                            else inMemoryBytes += versionBytes;
                                        }
                                    // Size genuinely unknown → downloaded into memory; charge the conservative nominal.
                                    if (sizeUnknown) inMemoryBytes = Math.Max(inMemoryBytes, LargeFileThresholdBytes);
                                    long charge = 2 * inMemoryBytes + spilledVersions * SpilledVersionChargeBytes;
                                    if (charge <= 0) charge = 2 * LargeFileThresholdBytes;
                                    budgetCharge = memoryBudget.ClampCharge(charge);
                                    await memoryBudget.WaitAsync(budgetCharge, ct);
                                    budgetHeld = budgetCharge;
                                }

                                // Acquire a global download slot — limits total concurrent Graph
                                // content downloads across all SPMI batches to maxParallel.
                                if (downloadController != null)
                                    await downloadController.WaitAsync(ct);
                            }
                            catch
                            {
                                if (largeHeld) largeFileGate?.Release();
                                if (budgetHeld > 0) memoryBudget?.Release(budgetHeld);
                                throw;
                            }
                            bool handedToConsumer = false;
                            try
                            {
                                if (verbosePerFile || isLargeFile) activityLog?.Report($"{pfx}↓ {job.SourceName}");
                                var data = await DownloadFileDataAsync(
                                    job, result, maxVersions, versionParallelism, existingFileId, ct,
                                    cachedMeta, cachedVersions,
                                    copyCustomColumns, columnMappings, bulkFieldCache,
                                    pfxLabel: pfx, activityLog: activityLog);
                                // Transfer the large slot AND the byte reservation to the consumer
                                // (see HoldsLargeSlot/HeldBudgetBytes): both are released only after
                                // this file's encrypted blobs finish uploading, so they bound the
                                // file's WHOLE in-memory lifetime, not just the download.
                                if (isLargeFile && largeFileGate != null)
                                    data = data with { HoldsLargeSlot = true };
                                if (budgetCharge > 0)
                                    data = data with { HeldBudgetBytes = budgetCharge };
                                await pipe.Writer.WriteAsync(data, ct);
                                handedToConsumer = true;
                            }
                            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
                            catch (Exception ex)
                            {
                                result.Status       = CopyStatus.Failed;
                                result.ErrorMessage = Loc.T("Svc_Mig_DownloadFailed", ex.Message);
                            }
                            finally
                            {
                                downloadController?.Release();
                                if (!handedToConsumer)
                                {
                                    if (isLargeFile) largeFileGate?.Release();
                                    if (budgetCharge > 0) memoryBudget?.Release(budgetCharge);
                                }
                            }
                        });
                }
                finally { pipe.Writer.Complete(); }
            }, cancellationToken);

            int packedInBatch = 0;
            // Upload blobs in parallel ACROSS files (bounded), not one file at a time. Awaiting each
            // file's upload before pulling the next made the upload stage serial across files — the
            // dominant prep bottleneck for libraries of many small files. Encryption stays sequential
            // in this consumer (builder.Files isn't thread-safe and AES is cheap); only the network
            // upload is parallelized. The gate bounds how many files' encrypted bytes are held at once.
            //
            // Concurrency is governed by the SHARED, ADAPTIVE uploadController (created in ExecuteAsync),
            // NOT a per-batch semaphore. A per-batch cap can't see the other batches: with up to
            // MaxConcurrentPrep batches packaging at once, even a per-batch 4 meant ~12 simultaneous
            // PUTs — enough to saturate the upload path and fail mid-size files with "Error while
            // copying content to a stream" (2026-07-18/19). The shared controller caps TOTAL concurrent
            // PUTs across all batches, starts small, ramps up under clean running, and halves on any
            // upload interruption (StepDown call in the retry loop below), so it self-tunes to the link.
            // Defensive fallback: if no controller was supplied (never happens from ExecuteAsync) keep a
            // small per-batch gate so uploads are still bounded.
            using var localUploadGate = uploadController == null
                ? new SemaphoreSlim(Math.Max(2, Math.Min(4, maxParallel)))
                : null;
            var uploadTasks = new List<Task>();

            // GUID → CopyResult, built as files are added, so per-item SP import errors can be
            // attributed back to the exact file. Written only in this sequential consumer loop.
            var listItemMap = new Dictionary<string, CopyResult>(StringComparer.OrdinalIgnoreCase);
            // CopyResult → its manifest entry, so a deferred target delete that fails can exclude
            // exactly that file from the manifest. Written only in the sequential consumer loop.
            var entryByResult = new Dictionary<CopyResult, MigrationPackageBuilder.FileEntry>();

            try
            {
            await foreach (var data in pipe.Reader.ReadAllAsync(batchCt))
            {
                int filesBefore = builder.Files.Count;
                // This iteration owns the file's large slot and byte reservation (if any) until
                // ownership passes to its upload task; every failure path before that hand-off
                // must release them here.
                bool ownsGateAndBudget = data.HoldsLargeSlot || data.HeldBudgetBytes > 0;
                try
                {
                    var versionStreams = data.Slots
                        .Select((ms, i) => (version: data.Versions[i], content: (Stream?)ms))
                        .Where(t => t.content != null)
                        .Select(t => (t.version, content: t.content!))
                        .ToList();

                    await builder.AddFileAsync(data.Job.SourceName, data.FolderRelPath, data.Metadata,
                        versionStreams, data.ExistingFileId, data.CustomFields, batchCt);

                    // Hand this file's blob upload off to run concurrently with other files' uploads.
                    var entry      = builder.Files[^1];
                    var dataResult = data.Result;
                    // Register EVERY GUID the manifest mints for this file — SP import errors reference
                    // different ids depending on error type ([File] errors carry the FileId, list-item
                    // errors the ListItemId, stream errors the StreamId). Keying only ListItemId left
                    // [File]-level errors unattributed (observed 2026-07-01: 3 MD5 errors reported, 1
                    // attributed — 2 failed files shown as Success in the grid).
                    entryByResult[dataResult]     = entry;
                    listItemMap[entry.ListItemId] = dataResult;
                    listItemMap[entry.FileId]     = dataResult;
                    foreach (var v in entry.Versions)
                    {
                        listItemMap[v.FileId]   = dataResult;
                        listItemMap[v.StreamId] = dataResult;
                    }
                    var versCount  = data.Versions.Count;
                    var fileName   = data.Job.SourceName;
                    // Back-pressure: cap in-flight uploads via the shared adaptive controller (or the
                    // defensive per-batch fallback). Also waits out any active upload-backoff window.
                    if (uploadController != null) await uploadController.WaitAsync(cancellationToken);
                    else await localUploadGate!.WaitAsync(cancellationToken);
                    uploadTasks.Add(Task.Run(async () =>
                    {
                        try
                        {
                            // Versions within a file upload sequentially; cross-file concurrency comes
                            // from the shared uploadController, so total concurrent blob PUTs stay within
                            // its current adaptive limit.
                            foreach (var version in entry.Versions)
                            {
                                // Either the in-memory form ([IV][ciphertext] in one array) or, for a very
                                // large version, a temp-file stream of ciphertext whose IV and MD5 were
                                // computed while it was encrypted (see MigrationPackageBuilder).
                                var content    = version.EncryptedContent;
                                var fileSource = version.EncryptedStream;
                                if (content == null && fileSource == null)
                                    throw new InvalidOperationException("Encrypted content already released.");
                                var ivB64 = Convert.ToBase64String(content != null ? content[..16] : version.Iv!);
                                // SPMI requires an MD5 for every content blob ("Missing MD5 property in
                                // Manifest and Azure Blob" otherwise). Small blobs get one implicitly:
                                // a single-request upload has Azure compute/store Content-MD5 itself. Blobs
                                // above the SDK's single-shot threshold (~256 MB) upload as blocks, which
                                // get NO automatic blob-level MD5 — so every large file failed import
                                // (observed 2026-07-01: all >2 GB files in a batch rejected). Compute it
                                // ourselves over exactly the uploaded bytes (ciphertext after the 16-byte
                                // IV prefix — SP validates the stored blob, which is encrypted).
                                var md5 = content != null
                                    ? System.Security.Cryptography.MD5.HashData(content.AsSpan(16))
                                    : version.ContentMd5!;
                                var opts  = new BlobUploadOptions
                                {
                                    Metadata    = new Dictionary<string, string> { ["IV"] = ivB64 },
                                    HttpHeaders = new BlobHttpHeaders { ContentHash = md5 },
                                };
                                var blob = dataClient.GetBlobClient(version.StreamId);

                                // Azure Storage's own internal retry (ClientOptions.Retry) already exhausts
                                // itself on sustained network blips — when it does it throws an
                                // AggregateException ("Retry failed after 6 tries. ... (Error while copying
                                // content to a stream.)"). The old catch listed specific types (IOException,
                                // HttpRequestException, RequestFailedException, OperationCanceledException)
                                // and AggregateException is NONE of them, so that exhausted-retry failure
                                // slipped straight past this loop to the outer handler with ZERO extra
                                // retries — the root cause of the ~40% upload failure rate on 2026-07-18.
                                // Retry ANY failure except genuine user cancellation, with a longer,
                                // more patient backoff. A fresh MemoryStream is needed each attempt since
                                // UploadAsync consumes it.
                                const int UploadMaxAttempts = 5;
                                for (int attempt = 0; ; attempt++)
                                {
                                    try
                                    {
                                        // A fresh MemoryStream per attempt (UploadAsync consumes it); the
                                        // temp-file stream is simply rewound to the start.
                                        Stream upload;
                                        if (content != null) upload = new MemoryStream(content, 16, content.Length - 16);
                                        else { fileSource!.Position = 0; upload = fileSource; }
                                        try { await blob.UploadAsync(upload, opts, cancellationToken); }
                                        finally { if (content != null) upload.Dispose(); }
                                        await blob.CreateSnapshotAsync(cancellationToken: cancellationToken);
                                        break;
                                    }
                                    catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
                                    // Anything else — including the AggregateException from Azure's own
                                    // exhausted retry, or an OperationCanceledException from the SDK's
                                    // 30-minute NetworkTimeout (ruled out as user cancellation above) —
                                    // is a transient upload failure; retry it rather than failing the file
                                    // on one bad window.
                                    catch (Exception) when (attempt < UploadMaxAttempts - 1)
                                    {
                                        int waitsecs = Math.Min(60, (attempt + 1) * 10);
                                        // Treat the interruption like a throttle: halve concurrent uploads
                                        // and pause new PUTs for the backoff window, so THIS retry (and every
                                        // other in-flight upload) runs at a lower, less-saturating width. The
                                        // controller's 2s step-down cooldown collapses a burst of simultaneous
                                        // interruptions into a single halving; the heartbeat ramps back up once
                                        // uploads run clean again. This is what makes 16 parallel copies safe
                                        // without any fixed upload cap.
                                        uploadController?.StepDown(TimeSpan.FromSeconds(waitsecs));
                                        activityLog?.Report(Loc.T("Svc_Mig_UploadInterruptedRetryingIn", pfx, fileName, waitsecs, attempt + 1, UploadMaxAttempts - 1));
                                        await Task.Delay(TimeSpan.FromSeconds(waitsecs), cancellationToken);
                                    }
                                }
                                version.ReleaseContent();
                            }
                            dataResult.VersionsCopied = versCount;
                            onFilePacked?.Report(data.Job.SourceSize ?? 0);
                            int n = Interlocked.Increment(ref packedInBatch);
                            if (!verbosePerFile && (n == 1 || n % milestoneStep == 0 || n == copyingCount))
                                activityLog?.Report(Loc.T("Svc_Mig_FilesPackaged", pfx, n, copyingCount));
                        }
                        // Let a real user cancellation propagate unchanged; anything else — including an
                        // OperationCanceledException from an exhausted-retry client timeout above — fails
                        // just this file so the rest of the batch can still complete.
                        catch (Exception ex) when (ex is not OperationCanceledException || !cancellationToken.IsCancellationRequested)
                        {
                            entry.Failed = true; // exclude from manifest — its blobs weren't all uploaded
                            dataResult.Status       = CopyStatus.Failed;
                            dataResult.ErrorMessage = Loc.T("Svc_Mig_UploadFailed", fileName, ex.Message);
                            // Never silent: this used to set ErrorMessage only, so a failed upload was
                            // invisible in the activity log and showed up solely as a bare "K failed"
                            // count with no reason (2026-07-18 — made this class of failure very hard to
                            // diagnose). Surface it like the download/import failure paths do.
                            activityLog?.Report(Loc.T("Svc_Mig_UploadFailedAfterRetries", pfx, fileName, ex.Message));
                        }
                        finally
                        {
                            // Uploaded or failed: either way none of this file's blobs are needed any more.
                            // Frees the in-memory arrays AND deletes any temp files still held for failures.
                            foreach (var v in entry.Versions) v.ReleaseContent();
                            if (uploadController != null) uploadController.Release();
                            else localUploadGate!.Release();
                            // End of this file's in-memory life (uploaded or failed, encrypted
                            // buffers nulled/dropped) — return its large slot and byte reservation.
                            if (data.HoldsLargeSlot) largeFileGate?.Release();
                            if (data.HeldBudgetBytes > 0) memoryBudget?.Release(data.HeldBudgetBytes);
                        }
                    }, cancellationToken));
                    ownsGateAndBudget = false; // upload task now owns both (released in its finally)
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    // AddFileAsync (encrypt) failed — the entry is the last added, so RemoveLastFile is
                    // still correct here (this runs serially, before any upload task for this file).
                    if (builder.Files.Count > filesBefore)
                        builder.RemoveLastFile();
                    data.Result.Status       = CopyStatus.Failed;
                    data.Result.ErrorMessage = Loc.T("Svc_Mig_PackageBuildFailed", ex.Message);
                }
                finally
                {
                    // Encryption is done (or failed) — free the original download buffers now.
                    foreach (var ms in data.Slots) ms?.Dispose();
                    // Slot/reservation never reached an upload task (encrypt failed, or the upload
                    // hand-off threw) — release here or the gates starve for the rest of the run.
                    if (ownsGateAndBudget)
                    {
                        if (data.HoldsLargeSlot) largeFileGate?.Release();
                        if (data.HeldBudgetBytes > 0) memoryBudget?.Release(data.HeldBudgetBytes);
                    }
                }
            }

            await producerTask;
            }
            catch
            {
                // The consumer loop (or the producerTask await just inside it) threw for some reason
                // other than the per-item catches above already handling it — fault-cancel batchCt so
                // producerTask's download loop/channel write unblocks instead of hanging, then observe
                // it (and any uploads already queued) so nothing here becomes an unobserved-task-
                // exception once this batch's gates/budget are released. The real failure is rethrown.
                batchFaultCts.Cancel();
                try { await producerTask; } catch { /* observed */ }
                foreach (var t in uploadTasks)
                {
                    try { await t; } catch { /* observed; uploadTasks already self-contain their own failures */ }
                }
                throw;
            }
            await Task.WhenAll(uploadTasks); // all blobs uploaded before the manifest is built

            // This batch's multi-hundred-MB buffers just became garbage — compact the Large Object
            // Heap so the memory actually returns to the OS. Without this the LOH fragments and the
            // heap floor ratchets upward across the run (observed 2026-07-18: 0.5 GB → 15 GB floor
            // over ~90 minutes; the resulting GC pauses surfaced as connection-reset storms).
            CompactLargeObjectHeap();

            // Step 5: upload manifest XML blobs to the metadata container.
            // Fetch the root folder GUID so the manifest can include an explicit SPFolder entry.
            // This is required for newly created empty libraries — without it SPMI cannot resolve
            // the parent folder for files and fails with "Missing file info for list item".
            var rootFolderGuid = await GetCachedFolderUniqueIdAsync(
                folderUniqueIdCache, targetSiteUrl, libraryServerRelUrl, cancellationToken);
            // A null root-folder GUID makes SPMI reject EVERY list item in the batch with the cryptic
            // "Missing file info for list item". Under heavy throttling the underlying REST call can
            // exhaust its retries and return null — so fail the batch CLEARLY and re-queueably rather
            // than submitting a manifest that's guaranteed to fail 100% with an opaque error.
            if (string.IsNullOrEmpty(rootFolderGuid))
                throw new Exception(Loc.T("Svc_Mig_CouldNotResolveTarget2"));

            // Resolve the real target GUID of every nested subfolder (and all ancestor folders) so the
            // manifest can declare an SPFolder object for each. SP requires every SPFile to be preceded
            // by its parent SPFolder; for files in subfolders, omitting these objects makes the list
            // item fail to resolve its parent → "Missing file info for list item" for every nested file.
            // The folders already exist on the target (pre-created in ExecuteAsync), so we fetch their
            // actual UniqueIds rather than inventing GUIDs (which would conflict with the live folders).
            var folderGuids   = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var allFolderPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (job, _) in fileTasks)
            {
                var p = job.TargetSubFolderPath?.Trim('/');
                if (string.IsNullOrEmpty(p)) continue;
                var segs = p.Split('/');
                for (int i = 1; i <= segs.Length; i++)
                    allFolderPaths.Add(string.Join('/', segs[..i]));
            }
            if (allFolderPaths.Count > 0)
            {
                var libRel       = libraryServerRelUrl.TrimEnd('/');
                var guidLock     = new object();
                var unresolved   = new List<string>();
                await Parallel.ForEachAsync(allFolderPaths,
                    new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = cancellationToken },
                    async (path, ct) =>
                    {
                        var guid = await GetCachedFolderUniqueIdAsync(folderUniqueIdCache, targetSiteUrl, $"{libRel}/{path}", ct);
                        if (!string.IsNullOrEmpty(guid))
                            lock (guidLock) folderGuids[path] = guid!;
                        else
                            lock (guidLock) unresolved.Add(path);
                    });

                // A subfolder whose GUID we couldn't resolve makes SPMI reject every file under it with
                // "Missing file info for list item". Rather than submit a manifest that's partly broken,
                // fail the whole batch clearly so it can be re-run (off-peak) intact.
                if (unresolved.Count > 0)
                    throw new Exception(Loc.T("Svc_Mig_CouldNotResolveTarget3", unresolved.Count, unresolved[0]));
            }

            // A path in folderGuids with no folderMetadata entry is a folder that isn't part of the
            // copied SOURCE tree at all — typically a pre-existing destination container the user
            // copied INTO (folderMetadata is built purely from source folders, see ExecuteAsync).
            // MigrationPackageBuilder's FolderTimeAndAuthor falls back to a hardcoded placeholder date
            // for any such gap, and SPMI's import actually STAMPS that placeholder onto the existing
            // target folder identified by its GUID — corrupting an unrelated folder's real Modified
            // date to "2000-01-01T00:00:00Z" (shows as Dec 31 1999 in a negative-UTC-offset timezone;
            // confirmed live 2026-08-02). Since there's no source folder to borrow real dates from,
            // fetch the container's own CURRENT dates instead — a self-referential no-op restate that
            // can't corrupt anything, unlike the placeholder.
            var effectiveFolderMetadata = folderMetadata != null
                ? new Dictionary<string, FileMetadata>(folderMetadata, StringComparer.OrdinalIgnoreCase)
                : new Dictionary<string, FileMetadata>(StringComparer.OrdinalIgnoreCase);
            var selfReferentialPaths = folderGuids.Keys
                .Where(p => !effectiveFolderMetadata.ContainsKey(p))
                .ToList();
            if (!string.IsNullOrEmpty(rootFolderGuid) && !effectiveFolderMetadata.ContainsKey(string.Empty))
                selfReferentialPaths.Add(string.Empty);
            if (selfReferentialPaths.Count > 0)
            {
                var metaLock = new object();
                var selfReferentialFailed = new List<string>();
                await Parallel.ForEachAsync(selfReferentialPaths,
                    new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = cancellationToken },
                    async (path, ct) =>
                    {
                        var guid = path.Length == 0 ? rootFolderGuid! : folderGuids[path];
                        // A failed or throttled read must not leave the manifest's placeholder date on a folder that already exists
                        // at the target (a delta run, or a copy into an existing folder), so it is retried before giving up.
                        FileMetadata? meta = null;
                        for (int attempt = 1; attempt <= 3 && !ct.IsCancellationRequested; attempt++)
                        {
                            meta = await spService.GetFolderOwnMetadataAsync(targetSiteUrl, guid);
                            if (meta?.CreatedDateTime != null && meta.ModifiedDateTime != null) break;
                            if (attempt < 3) await Task.Delay(attempt * 1000, ct);
                        }
                        if (meta != null)
                            lock (metaLock) effectiveFolderMetadata[path] = meta;
                        else
                            lock (metaLock) selfReferentialFailed.Add(path.Length == 0 ? "/" : path);
                    });
                if (selfReferentialFailed.Count > 0)
                    activityLog?.Report(Loc.T("Svc_Mig_FolderDatesUnread", selfReferentialFailed.Count, string.Join(" | ", selfReferentialFailed.Take(3))));
            }

            var logins = effectiveFolderMetadata.Values;
            await builder.ResolveLoginsAsync(logins, email => PackageLoginAsync(targetSiteUrl, email, cancellationToken));

            // Runs in the import worker, right before the import (see PreparedBatch.FinishAsync).
            async Task FinishAsync()
            {
            cancellationToken.ThrowIfCancellationRequested();
            // Deferred overwrite deletes. Every source download, encryption and blob upload for this
            // batch has succeeded by now, and every step that can still throw before the import
            // (target folder GUID resolution above) has passed — so this is the latest point at which
            // the delete can still drop a file from the manifest if it fails. Only files that are
            // still on track to import lose their target; a file that already Failed (download,
            // size limit, packaging, upload) or was Cancelled keeps its existing target untouched.
            // Bounded parallelism: each delete is several REST round-trips, and up to 250 per batch ran one after another.
            // A delete that has begun is never interrupted: its outcome must be known.
            var stopToken = cancellationToken;
            try
            {
                await Parallel.ForEachAsync(deferredDeletes.ToList(),
                    new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = cancellationToken },
                    async (item, _) =>
                    {
                        var (result, url) = item;
                        if (result.Status != CopyStatus.Copying) return;
                        if (await spService.PermanentlyDeleteFileAsync(targetSiteUrl, url, ct: CancellationToken.None)) { removedTargets.Add(result); return; }
                        result.Status       = CopyStatus.Failed;
                        result.ErrorMessage = Loc.T("Svc_Mig_CouldNotRemoveThe2");
                        if (entryByResult.TryGetValue(result, out var failedEntry)) failedEntry.Failed = true;
                    });
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested && !removedTargets.IsEmpty)
            {
                // Stopped halfway through the deletes. The files whose target is already gone still go to SharePoint, so nothing is lost;
                // the others keep their target and are left out.
                var gone = removedTargets.ToHashSet();
                foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying && !gone.Contains(t.result)))
                {
                    result.Status       = CopyStatus.Cancelled;
                    result.ErrorMessage = Loc.T("Svc_Cancelled");
                    if (entryByResult.TryGetValue(result, out var leftOut)) leftOut.Failed = true;
                }
            }
            if (!removedTargets.IsEmpty) stopToken = CancellationToken.None;

            // IfNewer behaves like overwrite from SPMI's perspective: stale targets are deleted just
            // above, so surviving imports must be allowed to replace.
            var spmiOverwrite = overwriteMode != OverwriteMode.Skip;
            System.Diagnostics.Debug.WriteLine(
                $"[Migration] manifest params: siteId={siteId} webId={webId} listId={listId}" +
                $" webRelUrl={webRelUrl} libraryTitle={libraryTitle} libraryServerRelUrl={libraryServerRelUrl}" +
                $" rootFolderGuid={rootFolderGuid ?? "(null)"} overwrite={spmiOverwrite}");

            activityLog?.Report(Loc.T("Svc_Mig_BuildingAndUploadingSPMI", pfx));
            var metadataClient = new BlobContainerClient(new Uri(metadataUri), blobOptions);   // same tuned retries as the data container
            var manifests = builder.BuildManifestXml(
                siteId, webId, listId,
                targetSiteUrl, webRelUrl, libraryTitle, libraryServerRelUrl,
                spmiOverwrite, rootFolderGuid, folderGuids, effectiveFolderMetadata);

            foreach (var (blobName, data) in manifests)
            {
                stopToken.ThrowIfCancellationRequested();
                System.Diagnostics.Debug.WriteLine($"[Migration] uploading manifest blob: {blobName} ({data.Length} bytes)");
                var ivB64m = Convert.ToBase64String(data[..16]);
                var optsM  = new BlobUploadOptions { Metadata = new Dictionary<string, string> { ["IV"] = ivB64m } };
                using var ms = new MemoryStream(data, 16, data.Length - 16);
                var metaBlob = metadataClient.GetBlobClient(blobName);
                await metaBlob.UploadAsync(ms, optsM, stopToken);
                await metaBlob.CreateSnapshotAsync(cancellationToken: stopToken);
            }
            }

            if (currentOnlyMisses > 0)
                activityLog?.Report(Loc.T("Svc_Mig_FileSCopiedCurrent", pfx, currentOnlyMisses));
            activityLog?.Report(Loc.T("Svc_Mig_PackagedFileReadyTo", pfx, copyingCount, (copyingCount == 1 ? "" : "s")));
            return new PreparedBatch(batchLabel, fileTasks, copyingCount, dataUri, metadataUri, encryptionKey, listItemMap, FinishAsync)
                { RemovedTargets = removedTargets };
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                // Cancelled, not Failed: this item was still Copying (never actually attempted)
                // when the run stopped — see CopyStatus.Cancelled.
                result.Status       = CopyStatus.Cancelled;
                result.ErrorMessage = Loc.T("Svc_Cancelled");
            }
        }
        catch (Exception ex)
        {
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                result.Status       = CopyStatus.Failed;
                result.ErrorMessage = ex.Message;
            }
        }
        // Prep failed (or was cancelled): return a sentinel with nothing to submit so the pipeline
        // skips the import for this batch and continues with the rest.
        return new PreparedBatch(batchLabel, fileTasks, 0, string.Empty, string.Empty, Array.Empty<byte>(),
            new Dictionary<string, CopyResult>());
    }

    // Phase 2 of a batch: submit the import job and poll to completion. Runs at most
    // MaxConcurrentImports wide (measured sweet spot ~2; SharePoint soft-cancels imports when too
    // many run concurrently). No-op when the prepared batch has nothing to import (all files
    // skipped, or prep failed).
    //
    // Returns the (job, result) pairs that were attributed a genuine "already exists" conflict when
    // the job hit a JobFatalError — empty otherwise. The caller uses this to retry the whole batch
    // once after clearing those specific conflicts, instead of accepting SPMI's blanket abort as final
    // for every other (perfectly valid) file in the batch.
    private async Task<List<(CopyJob job, CopyResult result)>> SubmitAndPollBatchAsync(
        PreparedBatch batch, string webId, string targetSiteUrl,
        IProgress<string>? activityLog, CancellationToken cancellationToken)
    {
        try { return await SubmitAndPollBatchCoreAsync(batch, webId, targetSiteUrl, activityLog, cancellationToken); }
        finally { AnnotateRemovedTargets(batch); }
    }

    // The previous target of a file was permanently deleted before the import (Overwrite / If newer). When that import then fails
    // or is canceled the file is simply gone from the target, so the row says so instead of reading like an ordinary failure.
    private static void AnnotateRemovedTargets(PreparedBatch batch)
    {
        if (batch.RemovedTargets.IsEmpty) return;
        foreach (var result in batch.RemovedTargets)
        {
            if (result.Status is not (CopyStatus.Failed or CopyStatus.Cancelled)) continue;
            var note = Loc.T(batch.HandedOver && result.Status == CopyStatus.Cancelled ? "Svc_Mig_TargetRemovedStopped" : "Svc_Mig_TargetRemovedImportFailed");
            if ((result.ErrorMessage ?? string.Empty).Contains(note, StringComparison.Ordinal)) continue;
            result.ErrorMessage = string.IsNullOrEmpty(result.ErrorMessage) ? note : $"{result.ErrorMessage} {note}";
        }
    }

    private async Task<List<(CopyJob job, CopyResult result)>> SubmitAndPollBatchCoreAsync(
        PreparedBatch batch, string webId, string targetSiteUrl,
        IProgress<string>? activityLog, CancellationToken cancellationToken)
    {
        if (batch.CopyingCount == 0) return new List<(CopyJob job, CopyResult result)>();

        var pfx       = string.IsNullOrEmpty(batch.BatchLabel) ? "" : $"[{batch.BatchLabel}] ";
        var fileTasks = batch.FileTasks;
        try
        {
            if (batch.FinishAsync != null) await batch.FinishAsync();
            // The rows actually being imported. A row that failed BEFORE submission (download, size limit,
            // packaging, upload, delete conflict) is not in this import, so SharePoint's error count can't
            // include it — it must not be counted when checking for unattributed import errors below.
            var submitted = fileTasks.Where(t => t.result.Status == CopyStatus.Copying)
                                     .Select(t => t.result).ToHashSet();
            if (submitted.Count == 0) return new List<(CopyJob job, CopyResult result)>();
            var metadataClient = new BlobContainerClient(new Uri(batch.MetadataUri));

            // Step 6: submit the migration job
            var jobId = await spService.CreateMigrationJobEncryptedAsync(
                targetSiteUrl, webId, batch.DataUri, batch.MetadataUri, batch.EncryptionKey,
                batch.RemovedTargets.IsEmpty ? cancellationToken : CancellationToken.None);   // the old files are gone: their replacements must be handed over
            batch.HandedOver = true;
            System.Diagnostics.Debug.WriteLine($"[Migration] submitted job: {jobId}");
            activityLog?.Report(Loc.T("Svc_Mig_SubmittedToSharePointWaiting", pfx));

            // Step 7: poll until JobEnd. Attribute each per-item error to its exact file via the
            // list-item GUID in the message, so we can mark only the truly-failed files (not the
            // whole batch) and report an honest imported/failed count.
            bool   fatal          = false;
            string? fatalMsg      = null;
            bool   seenJobStart   = false;
            bool   sawJobEnd      = false;
            int    liveErrorCount = 0; // per-item errors surfaced live so failures show as they happen
            int    totalErrorsReported = 0;
            await foreach (var evt in spService.PollMigrationJobAsync(targetSiteUrl, jobId, cancellationToken))
            {
                if (evt.TryGetProperty("Event", out var evtName))
                {
                    var name = evtName.GetString();
                    if (name == "JobStart" && !seenJobStart)
                    {
                        seenJobStart = true;
                        activityLog?.Report(Loc.T("Svc_Mig_SharePointImportStarted", pfx));
                    }
                    else if (name == "JobProgress")
                    {
                        if (evt.TryGetProperty("ObjectsProcessed", out var proc) &&
                            proc.ValueKind == System.Text.Json.JsonValueKind.Number)
                            activityLog?.Report(Loc.T("Svc_Mig_SPImportingFiles", pfx, proc.GetInt32(), batch.CopyingCount));
                    }
                    if (name == "JobEnd")
                    {
                        sawJobEnd = true;
                        if (evt.TryGetProperty("TotalErrors", out var te) &&
                            te.ValueKind == JsonValueKind.Number)
                            totalErrorsReported = te.GetInt32();
                        break;
                    }
                    if (name == "JobFatalError")
                    {
                        fatalMsg = evt.TryGetProperty("Message", out var m) ? m.GetString() : Loc.T("Svc_Mig_UnknownError");
                        activityLog?.Report(Loc.T("Svc_Mig_FatalError", pfx, fatalMsg));
                        // Log the full SP event — may contain an error code or richer reason
                        // (e.g. "Operation canceled" can mean concurrent-job limit, SAS expiry, bad manifest).
                        activityLog?.Report($"  SP event: {evt}");
                        fatal = true;
                    }
                    else if (name == "JobError")
                    {
                        var msg = evt.TryGetProperty("Message", out var m) ? m.GetString() : Loc.T("Svc_Mig_UnknownError");
                        liveErrorCount++;
                        // Attribute to the exact file and mark it Failed so it shows in the Failed filter
                        // and can be re-copied. The GUID isn't always in Message (the MD5 errors carry
                        // none there) — scan the WHOLE event for any GUID we minted for this batch; only
                        // manifest-minted ids can match the map, so job/correlation GUIDs are inert.
                        foreach (System.Text.RegularExpressions.Match gm in GuidRegex.Matches(evt.ToString()))
                        {
                            if (batch.ListItemMap.TryGetValue(gm.Value, out var failedRes)
                                && failedRes.Status == CopyStatus.Copying)
                            {
                                failedRes.Status       = CopyStatus.Failed;
                                failedRes.ErrorMessage = msg;
                                break;
                            }
                        }
                        // Surface the first handful LIVE (as SP reports them) so a failing batch is
                        // visible immediately; suppress the rest to avoid flooding the feed.
                        if (liveErrorCount <= 5)
                            activityLog?.Report(Loc.T("Svc_Mig_ImportError", pfx, liveErrorCount, msg));
                        else if (liveErrorCount == 6)
                            activityLog?.Report(Loc.T("Svc_Mig_MoreErrorsThisBatch", pfx));
                        System.Diagnostics.Debug.WriteLine($"[Migration] JobError #{liveErrorCount}: {msg}");
                    }
                }
            }

            // Never fabricate Success: if polling ended without a JobEnd (cancellation, hung poll
            // endpoint, job evicted server-side) the import outcome is unknown for every file
            // still in flight — surface that honestly instead of promoting them below.
            cancellationToken.ThrowIfCancellationRequested();
            if (!sawJobEnd && !fatal)
                throw new Exception(Loc.T("Svc_Mig_ImportPollingEndedBefore"));

            // Fetch SP's report BEFORE final marking: the .err file names every failed object with its
            // GUID, while the live queue events sometimes omit it (observed with the MD5 errors) — any
            // failure left unattributed at this point would be marked Success below.
            if (fatal || liveErrorCount > 0 || totalErrorsReported > 0)
                await TryLogMigrationReportAsync(metadataClient, jobId, batch.EncryptionKey, activityLog, pfx,
                    attributeMap: batch.ListItemMap);

            // If SP reported more errors than we could attribute to a specific file (no minted GUID
            // in the live event or any .err line), never promote the remainder to Success blindly —
            // confirm each still-in-flight file actually landed on the target. A lookup failure here
            // marks the file Failed (re-runnable), which is the safe direction; fabricated Success
            // is not.
            // Only failures among the SUBMITTED rows count as attributed: counting every Failed row let
            // five pre-submission download failures mask three real, unattributed import failures
            // (3 > 5 is false → existence check skipped → the three promoted to Success below).
            int attributedFailed = fileTasks.Count(t => submitted.Contains(t.result) && t.result.Status == CopyStatus.Failed);
            int reportedErrors   = Math.Max(liveErrorCount, totalErrorsReported);
            if (!fatal && reportedErrors > attributedFailed)
            {
                var unconfirmed = fileTasks.Where(t => t.result.Status == CopyStatus.Copying).ToList();
                if (unconfirmed.Count > 0)
                {
                    activityLog?.Report(Loc.T("Svc_Mig_ImportErrorSCould", pfx, reportedErrors - attributedFailed, unconfirmed.Count));
                    await Parallel.ForEachAsync(unconfirmed,
                        new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                        async (t, ct) =>
                        {
                            var (job, result) = t;
                            var subPath = job.TargetSubFolderPath ?? string.Empty;
                            var lib     = job.TargetLibraryServerRelativeUrl;
                            var fileUrl = string.IsNullOrEmpty(subPath)
                                ? $"{lib}/{job.SourceName}"
                                : $"{lib}/{subPath}/{job.SourceName}";
                            if ((await spService.GetFileExistenceAsync(targetSiteUrl, fileUrl, ct)).State != SharePointService.FileExistence.Exists)
                            {
                                result.Status       = CopyStatus.Failed;
                                result.ErrorMessage = Loc.T("Svc_Mig_SharePointReportedImportErrors");
                            }
                        });
                }
            }

            // A fatal abort stops the job, but the files SharePoint had already imported stay imported (see the note at the retry above).
            // Blanket-failing every file that was not yet attributed overstated the damage and had the next run redo finished work, so on
            // a fatal abort look at what is actually on the target: present = imported before the abort, absent or unknown = failed.
            if (fatal)
            {
                var undecided = fileTasks.Where(t => t.result.Status == CopyStatus.Copying).ToList();
                if (undecided.Count > 0)
                    await Parallel.ForEachAsync(undecided,
                        new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                        async (t, ct) =>
                        {
                            var (job, result) = t;
                            var subPath = job.TargetSubFolderPath ?? string.Empty;
                            var lib     = job.TargetLibraryServerRelativeUrl;
                            var fileUrl = string.IsNullOrEmpty(subPath) ? $"{lib}/{job.SourceName}" : $"{lib}/{subPath}/{job.SourceName}";
                            var state = (await spService.GetFileExistenceAsync(targetSiteUrl, fileUrl, ct)).State;
                            if (state == SharePointService.FileExistence.Exists) result.Status = CopyStatus.Success;
                            // otherwise it stays Copying and the loop below fails it with the job's fatal message
                        });
            }

            // Step 8: mark results accurately. Files already Failed (attributed above, or upload failures)
            // stay Failed; on a fatal abort every not-yet-succeeded file fails; otherwise the rest succeeded.
            foreach (var (_, result) in fileTasks)
            {
                if (result.Status != CopyStatus.Copying) continue; // already Failed/Skipped
                if (fatal)
                {
                    result.Status       = CopyStatus.Failed;
                    result.ErrorMessage ??= fatalMsg ?? Loc.T("Svc_Mig_MigrationJobFatalError");
                }
                else
                {
                    result.Status = CopyStatus.Success;
                }
            }

            int failedCount   = fileTasks.Count(t => t.result.Status == CopyStatus.Failed);
            int importedCount = Math.Max(0, batch.CopyingCount - failedCount);

            if (fatal)
            {
                activityLog?.Report(Loc.T("Svc_Mig_ImportFAILEDFatalAbort", pfx, importedCount, batch.CopyingCount, failedCount));
            }
            else if (failedCount > 0 || liveErrorCount > 0 || totalErrorsReported > 0)
            {
                // Reconcile counts: if SP/JobError reported more errors than we could attribute to a
                // specific GUID, surface the discrepancy so a silent shortfall is never hidden.
                int reported = Math.Max(failedCount, Math.Max(liveErrorCount, totalErrorsReported));
                var extra = reported > failedCount ? " " + Loc.T("Svc_Mig_ErrorsReportedAttributed", reported, failedCount) : "";
                activityLog?.Report(Loc.T("Svc_Mig_ImportFinishedWithErrors", pfx, importedCount, batch.CopyingCount, failedCount, extra));
            }
            else
            {
                activityLog?.Report(Loc.T("Svc_Mig_ImportCompleteFileImported", pfx, importedCount, (importedCount == 1 ? "" : "s")));
            }

            // Only a fatal abort warrants a batch-wide retry — the plain "some items failed" path
            // already reports honest per-file results and doesn't need a whole-batch redo.
            return fatal
                ? fileTasks.Where(t => t.result.Status == CopyStatus.Failed &&
                    t.result.ErrorMessage != null &&
                    t.result.ErrorMessage.Contains("already exists", StringComparison.OrdinalIgnoreCase)).ToList()
                : new List<(CopyJob job, CopyResult result)>();
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                // Cancelled, not Failed: this item was still Copying (never actually attempted)
                // when the run stopped — see CopyStatus.Cancelled.
                result.Status       = CopyStatus.Cancelled;
                result.ErrorMessage = Loc.T("Svc_Cancelled");
            }
            return new List<(CopyJob job, CopyResult result)>();
        }
        catch (Exception ex)
        {
            // Unlike every other failure path in this method, a throw here (e.g. job submission
            // itself failing/timing out before a job ID is even obtained) used to mark files Failed
            // with no activity-log line at all — a batch could die silently mid-run with nothing to
            // show why. Always surface it, matching the "✗ ... FAILED" convention used elsewhere.
            activityLog?.Report(Loc.T("Svc_Mig_ImportFAILED", pfx, ex.Message));
            foreach (var (_, result) in fileTasks.Where(t => t.result.Status == CopyStatus.Copying))
            {
                result.Status       = CopyStatus.Failed;
                result.ErrorMessage = ex.Message;
            }
            return new List<(CopyJob job, CopyResult result)>();
        }
    }

    // One lookup per person and site for the whole run, whatever the number of batches; somebody the target does not know is remembered too.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, Lazy<Task<string?>>> _packageLogins = new(StringComparer.OrdinalIgnoreCase);
    private async Task<string?> PackageLoginAsync(string siteUrl, string email, CancellationToken ct)
    {
        var key = $"{siteUrl}|{email}";
        var lookup = _packageLogins.GetOrAdd(key, _ => new Lazy<Task<string?>>(() => spService.ResolveTargetLoginAsync(siteUrl, email, ct)));
        try { return await lookup.Value; }
        catch (Exception ex) when (!(ex is OperationCanceledException && ct.IsCancellationRequested)) { _packageLogins.TryRemove(key, out _); return null; }
        catch { _packageLogins.TryRemove(key, out _); throw; }
    }

    // Cross-tenant only. Finds the distinct people named as author/editor across the files (and their
    // versions) in this library, maps them, and records the ones the target tenant cannot resolve. Checked
    // once per account per run (see UnresolvedIdentityLog.TryMarkChecked), a few at a time.
    private async Task CheckPackageUsersAsync(
        IReadOnlyDictionary<string, (FileMetadata Metadata, List<Microsoft.Graph.Models.DriveItemVersion>? Versions)> metaCache,
        string targetSiteUrl, IProgress<string>? activityLog, CancellationToken ct)
    {
        if (!spService.IsCrossTenant) return;

        // source email → how many files/versions name them
        var occurrences = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        void Count(string? email)
        {
            if (string.IsNullOrWhiteSpace(email)) return;
            occurrences[email.Trim()] = occurrences.GetValueOrDefault(email.Trim()) + 1;
        }
        foreach (var (metadata, versions) in metaCache.Values)
        {
            Count(metadata.CreatedByEmail);
            Count(metadata.ModifiedByEmail);
            if (versions != null)
                foreach (var v in versions) Count(SharePointService.GetIdentityEmail(v.LastModifiedBy?.User));
        }

        var toCheck = occurrences.Keys.Where(spService.Unresolved.TryMarkChecked).ToList();
        int missing = 0;
        await Parallel.ForEachAsync(toCheck,
            new ParallelOptions { MaxDegreeOfParallelism = 4, CancellationToken = ct },
            async (source, token) =>
            {
                var mapped = spService.Identity.MapEmail(source) ?? source;
                if (await spService.TargetUserExistsAsync(targetSiteUrl, mapped, token)) return;
                spService.Unresolved.Record(source, mapped, "author", occurrences[source]);
                Interlocked.Increment(ref missing);
            });

        if (missing > 0)
            activityLog?.Report(Loc.T("Svc_Mig_PeopleNotInTarget", missing));
    }

    // True when the target copy of this job's file is at least as new as the source (same tolerance
    // as the If-newer pre-flight). A target Graph can't see (zombie row) or a missing date is NOT
    // up to date — it has to be cleared for the import to succeed. A lookup that throws propagates:
    // the retry then leaves the file blocked instead of purging a target it couldn't compare.
    private async Task<bool> TargetIsUpToDateAsync(CopyJob job, string subPath)
    {
        var relative = string.IsNullOrEmpty(subPath) ? job.SourceName : $"{subPath}/{job.SourceName}";
        var targetItemId = await spService.ResolveItemIdByPathAsync(job.TargetDriveId, job.TargetParentItemId, relative);
        if (targetItemId == null) return false;
        var target = await spService.GetFileMetadataAsync(job.TargetDriveId, targetItemId);
        var sourceModified = job.SourceModified
            ?? (await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)).ModifiedDateTime;
        return sourceModified is { } s && target.ModifiedDateTime is { } t && TimestampComparer.IsUpToDate(s, t);
    }

    private sealed record DownloadedFile(
        CopyJob Job,
        CopyResult Result,
        string FolderRelPath,
        string? ExistingFileId,
        FileMetadata Metadata,
        List<Microsoft.Graph.Models.DriveItemVersion> Versions,
        Stream?[] Slots,
        Dictionary<string, string>? CustomFields)
    {
        // True when this file still owns a largeFileGate slot. The producer transfers ownership
        // here instead of releasing after download: the file's bytes stay in memory well past the
        // download (raw stream in the pipe, then the AES-encrypted copy queued for upload), so
        // releasing at download-end let more large files start while earlier ones' encrypted
        // buffers were still piled up awaiting upload — the gate bounded only the first third of
        // each file's memory lifetime. Whoever ends the file's in-memory life (upload task's
        // finally, or the consumer's failure path) releases the slot.
        public bool HoldsLargeSlot { get; init; }

        // Bytes this file has reserved from the global TransferMemoryBudget (0 = none). Same
        // ownership rules and release sites as HoldsLargeSlot.
        public long HeldBudgetBytes { get; init; }
    }

    private async Task<DownloadedFile> DownloadFileDataAsync(
        CopyJob job,
        CopyResult result,
        int maxVersions,
        int maxParallel,
        string? existingFileId,
        CancellationToken ct,
        FileMetadata? prefetchedMetadata = null,
        List<Microsoft.Graph.Models.DriveItemVersion>? prefetchedVersions = null,
        bool copyCustomColumns = false,
        List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        string pfxLabel = "",
        IProgress<string>? activityLog = null)
    {
        FileMetadata metadata;
        List<Microsoft.Graph.Models.DriveItemVersion> allVersions;

        // Metadata and versions are resolved INDEPENDENTLY: the producer may supply versions (even a
        // synthetic current-only list for a cache-miss file, to keep the batch within its entry budget)
        // while leaving metadata null so it's fetched here. Only fetch what wasn't supplied.
        if (prefetchedMetadata != null && prefetchedVersions != null)
        {
            metadata    = prefetchedMetadata;
            allVersions = prefetchedVersions;
        }
        else if (prefetchedVersions != null)
        {
            // Versions supplied (e.g. current-only for a cache miss); fetch just the metadata.
            metadata    = await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId);
            allVersions = prefetchedVersions;
        }
        else
        {
            // Nothing prefetched — fall back to individual Graph calls for both.
            var metaTask     = spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId);
            var versionsTask = spService.GetVersionsAsync(job.SourceDriveId, job.SourceItemId);
            await Task.WhenAll(metaTask, versionsTask);
            metadata    = metaTask.Result;
            allVersions = versionsTask.Result;
        }
        await spService.LoadModerationAsync(job.SourceDriveId, job.SourceItemId, job.TargetDriveId, job.TargetParentItemId, metadata, ct);
        if (metadata.ModerationStatus is 1 or 2 || (metadata.ModerationStatus == 0 && !string.IsNullOrEmpty(metadata.ModerationComments))) { result.PostImportModerationStatus = metadata.ModerationStatus; result.PostImportModerationComments = metadata.ModerationComments; }
        var versions    = maxVersions > 0 && allVersions.Count > maxVersions
            ? allVersions.TakeLast(maxVersions).ToList()
            : allVersions;
        await spService.EnrichVersionEditorsAsync(job.SourceDriveId, job.SourceItemId, versions, ct);

        // The import takes a file's creator and Created date from its FIRST version, so a file whose Created By differs from that version's
        // editor (content an earlier migration tool moved) needs a stamp afterwards, and so does one with a person that has no email.
        if ((string.IsNullOrEmpty(metadata.CreatedByEmail) || string.IsNullOrEmpty(metadata.ModifiedByEmail)) && (metadata.CreatedDateTime != null || metadata.ModifiedDateTime != null))
            result.PostImportMetadata = metadata;
        else if (versions.Count > 1 && !string.IsNullOrEmpty(metadata.CreatedByEmail) &&
                 !string.Equals(SharePointService.GetIdentityEmail(versions[0].LastModifiedBy?.User), metadata.CreatedByEmail, StringComparison.OrdinalIgnoreCase))
            result.PostImportMetadata = metadata;
        result.VersionsTotal      = versions.Count;
        result.VersionsBytesTotal = versions.Sum(v => v.Size ?? metadata.Size ?? job.SourceSize ?? 0);

        // Download all version content concurrently, buffering each stream immediately so the
        // HTTP connection is consumed before it can go stale. Index-keyed array preserves order.
        var slots = new Stream?[versions.Count];
        long dlId = RegisterDownload(job.SourceName, metadata.Size ?? job.SourceSize ?? 0);
        try
        {
        await Parallel.ForEachAsync(
            Enumerable.Range(0, versions.Count),
            new ParallelOptions { MaxDegreeOfParallelism = maxParallel, CancellationToken = ct },
            async (idx, _) =>
            {
                var version = versions[idx];
                bool isLast = idx == versions.Count - 1;
                // Historical (non-current) versions need their own id to download. The current version
                // (isLast) is fetched from the file's current content and needs no id — so a null id is
                // fine there. This is the case for the synthetic single-version entry produced when the
                // /versions list is skipped for a known single-version file; skipping it here (as the old
                // unconditional guard did) left its content slot null → empty Versions → IndexOutOfRange.
                if (!isLast && version.Id == null) return;
                // Pre-size the buffer when the version's byte size is known: letting MemoryStream
                // grow by doubling allocates ~2× the file size in cumulative LOH churn per version,
                // which at multi-GB scale is real GC pressure on top of an already-bounded budget.
                long expectedBytes = version.Size ?? metadata.Size ?? 0;
                // A very large version streams into a temp file instead of a MemoryStream (see
                // CreateSpillFile). Everything below treats both as a seekable Stream: Length is still
                // "bytes that survived the previous attempt", so Range-resume works the same way.
                Stream ms = expectedBytes >= LargeFileThresholdBytes
                    ? CreateSpillFile()
                    : expectedBytes > 0 && expectedBytes <= int.MaxValue
                        ? new MemoryStream((int)expectedBytes)
                        : new MemoryStream();
                try
                {
                // Separate budgets: a throttle is expected to clear (patient), a connection reset gets a few short retries, and a
                // permanent HTTP error (403/404/410...) is not retried at all. They used to share one counter, so three
                // throttle waits left a single reset as fatal, and a 404 was retried three times for nothing.
                int throttleWaits = 0, resetRetries = 0;
                string? etag = null;   // identifies the version of the file the buffered bytes came from
                for (int attempt = 0; ; attempt++)
                {
                    // RESUME, don't restart: a reset partway through a multi-GB scan used to discard
                    // everything received so far and redownload the entire file from byte 0 on every
                    // retry — on a run where resets hit almost every large file 1-3 times, that meant
                    // downloading several GB two or three times over for a single file (observed
                    // 2026-07-18: ~1 file packaged per 1.8 minutes system-wide, ETA 160+ hours). ms's
                    // current Length IS how many bytes survived the previous attempt, so ask the
                    // server to continue from exactly there via Range instead of clearing it.
                    long resumeFrom = ms.Length;
                    try
                    {
                        var content = await spService.DownloadContentRangeAsync(
                            job.SourceDriveId, job.SourceItemId, isLast ? null : version.Id, resumeFrom, ct,
                            ifMatchETag: resumeFrom > 0 ? etag : null);

                        // The file changed between the reset and the resume (a different ETag): the buffered bytes belong to the
                        // old content, so start over instead of splicing two versions together.
                        if (resumeFrom > 0 && etag is not null && content.ETag is not null && content.ETag != etag)
                        {
                            await content.Content.DisposeAsync();
                            ms.SetLength(0);
                            etag = null;
                            activityLog?.Report(Loc.T("Svc_Mig_SourceChangedRestart", pfxLabel, job.SourceName));
                            continue;
                        }
                        etag ??= content.ETag;

                        // Some intermediary in the redirect chain can ignore the Range header and
                        // return the WHOLE file from byte 0 (200, not 206) — appending that to bytes
                        // already buffered would silently corrupt the content, so only append when
                        // the server actually confirmed it's continuing from our offset; otherwise
                        // discard the partial buffer and restart clean, same as before this change.
                        bool resumed = resumeFrom > 0 && content.IsPartial && content.StartOffset == resumeFrom;
                        if (resumeFrom > 0 && !resumed) ms.SetLength(0);

                        await using (content.Content)
                        {
                            ms.Position = ms.Length; // append point (0 on a fresh/reset stream)
                            await CopyRunControl.CopyThrottledAsync(content.Content, ms, ct);
                        }
                        ms.Position = 0;
                        slots[idx] = ms;
                        break;
                    }
                    catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
                    // Content-download throttle (429/503): the controller has already stepped down (the
                    // event fired in DownloadContentRangeAsync). Wait out the server's real Retry-After
                    // and retry MORE patiently than a reset — a throttle is expected to clear, so failing
                    // the file after 3 short waits (the reset budget below) would abandon it needlessly
                    // under sustained throttling. Resumes from bytes already buffered.
                    // 412 on the resume: the If-Match above says the source changed since the first bytes — start over.
                    catch (System.Net.Http.HttpRequestException pre) when (pre.StatusCode == System.Net.HttpStatusCode.PreconditionFailed && ms.Length > 0)
                    {
                        ms.SetLength(0);
                        etag = null;
                        activityLog?.Report(Loc.T("Svc_Mig_SourceChangedRestart", pfxLabel, job.SourceName));
                    }
                    catch (SharePointService.DownloadThrottledException tex) when (throttleWaits < 6)
                    {
                        throttleWaits++;
                        var wait = tex.RetryAfter > TimeSpan.Zero ? tex.RetryAfter : TimeSpan.FromSeconds(10);
                        var resumeNote = ms.Length > 0 ? Loc.T("Svc_Mig_ResumingFromMB", ms.Length / (1024.0 * 1024)) : "";
                        activityLog?.Report(Loc.T("Svc_Mig_DownloadThrottledWaitingS", pfxLabel, job.SourceName, wait.TotalSeconds, throttleWaits, resumeNote));
                        await Task.Delay(wait, ct);
                    }
                    // A MemoryStream past int.MaxValue is a hard size limit, not a transient network
                    // failure — retrying re-downloads the whole multi-GB file for nothing.
                    catch (System.IO.IOException ex) when (ex.Message.Contains("Stream was too long", StringComparison.OrdinalIgnoreCase))
                    {
                        throw new NotSupportedException(
                            Loc.T("Svc_Mig_HasAVersionLarger", job.SourceName), ex);
                    }
                    // HTTP/2 stream resets surface as HttpRequestException, not IOException — must be
                    // caught alongside it or a single mid-stream RST_STREAM fails the file outright. A
                    // stalled connection surfaces as OperationCanceledException from the client's own
                    // 30-minute request timeout (ruled out as real cancellation above) and deserves the
                    // same retry, not silent treatment as a cancel that then stalls the whole batch.
                    catch (Exception ex) when (resetRetries < 3 && (ex is System.IO.IOException
                                                              || (ex is System.Net.Http.HttpRequestException hre && !IsPermanentHttpError(hre))
                                                              || ex is OperationCanceledException))
                    {
                        resetRetries++;
                        int waitsecs = resetRetries * 5;
                        var resumeNote = ms.Length > 0 ? Loc.T("Svc_Mig_ResumingFromMB", ms.Length / (1024.0 * 1024)) : "";
                        activityLog?.Report(Loc.T("Svc_Mig_ConnectionRetryingInS", pfxLabel, job.SourceName, (ex is OperationCanceledException ? Loc.T("Svc_Mig_TimedOut") : Loc.T("Svc_Mig_Reset")), waitsecs, resetRetries, resumeNote));
                        await Task.Delay(TimeSpan.FromSeconds(waitsecs), ct);
                    }
                }
                }
                finally
                {
                    // A buffer that never reached `slots` (the download failed or was cancelled) would
                    // otherwise linger — for a spill file, until a finalizer ran.
                    if (slots[idx] == null) ms.Dispose();
                }
            });
        }
        finally { UnregisterDownload(dlId); }

        // Custom field values are NOT packaged: the manifest's standalone SPListItem objects (the
        // only element SPMI accepts <Fields> on) were removed because they caused "Missing file
        // info" import failures (see MigrationPackageBuilder.EmitStandaloneListItems). Fetching
        // per-file field data here was pure waste — one sequential Graph round-trip per file,
        // during the throttle-sensitive download phase, feeding data the manifest never emits.
        // CopyService surfaces a warning when custom columns are requested in this mode.
        Dictionary<string, string>? customFields = null;

        var folderRelPath = string.IsNullOrEmpty(job.TargetSubFolderPath)
            ? ""
            : job.TargetSubFolderPath.TrimStart('/');

        // "Fix links": the current (last) version of an Office file gets its links to copied content pointed at the copy, before the package
        // is built, so the manifest's size and hash are those of the rewritten file. Older versions keep the links they had.
        if (slots.Length > 0 && slots[^1] is { } current && current is not FileStream && LinkFixing.IsCandidateFile(job.SourceName))
        {
            var (rewritten, linksFixed) = await LinkFixing.FixOfficeAsync(current, job.SourceName, job.TargetDisplayPath, job.VerifyKey, ct);
            if (rewritten != null)
            {
                slots[^1] = rewritten;
                await current.DisposeAsync();
                if (linksFixed > 0) result.ErrorMessage ??= Loc.T("Link_RowNote", linksFixed);
            }
        }

        return new DownloadedFile(job, result, folderRelPath, existingFileId,
            metadata, versions, slots, customFields);
    }

    // Resolves a folder's SharePoint UniqueId, retrying when the call comes back empty. The underlying
    // REST sender already retries 429s a few times, but under heavy sustained throttling it can exhaust
    // those and return null — and a null folder GUID silently breaks the manifest's file→folder linkage
    // (SPMI then rejects every affected list item with "Missing file info"). These GUIDs are
    // manifest-critical, so retry harder (riding out throttle windows) before giving up.
    private async Task<string?> ResolveFolderUniqueIdResilientAsync(
        string siteUrl, string folderServerRelativeUrl, CancellationToken ct)
    {
        // The folder was already provisioned, so a null result here is a transient throttle, not a real
        // 404 — keep retrying (with backoff, on top of the REST sender's own 429 waits) until it returns.
        const int maxAttempts = 10;
        for (int attempt = 0; attempt < maxAttempts; attempt++)
        {
            ct.ThrowIfCancellationRequested();
            var (guid, status) = await spService.TryGetLibraryRootFolderUniqueIdAsync(siteUrl, folderServerRelativeUrl, ct);
            if (!string.IsNullOrEmpty(guid)) return guid;
            // The request itself was refused (400 bad request, 414 URL too long): waiting will not change that.
            if (status is 400 or 414) return null;
            if (attempt < maxAttempts - 1)
                await Task.Delay(TimeSpan.FromSeconds(Math.Min(30, 5 * (attempt + 1))), ct);
        }
        return null;
    }

    // Resolves a folder's UniqueId through a cross-batch cache so each folder is resolved at most once
    // for the whole copy (the deep folder tree repeats across all 40+ batches; re-resolving it per batch
    // multiplied the throttle exposure). cacheKey is the folder's server-relative URL.
    private async Task<string?> GetCachedFolderUniqueIdAsync(
        System.Collections.Concurrent.ConcurrentDictionary<string, string>? cache,
        string siteUrl, string folderServerRelativeUrl, CancellationToken ct)
    {
        if (cache != null && cache.TryGetValue(folderServerRelativeUrl, out var cached))
            return cached;
        var guid = await ResolveFolderUniqueIdResilientAsync(siteUrl, folderServerRelativeUrl, ct);
        if (!string.IsNullOrEmpty(guid) && cache != null)
            cache[folderServerRelativeUrl] = guid!;
        return guid;
    }

    // Matches a standard GUID anywhere in a string (e.g. the list-item id in an SP import error).
    private static readonly System.Text.RegularExpressions.Regex GuidRegex = new(
        @"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}",
        System.Text.RegularExpressions.RegexOptions.Compiled);

    private static async Task TryLogMigrationReportAsync(
        Azure.Storage.Blobs.BlobContainerClient metadataClient, string jobId, byte[] key,
        IProgress<string>? activityLog = null, string? pfx = null,
        IReadOnlyDictionary<string, CopyResult>? attributeMap = null)
    {
        foreach (var suffix in new[] { ".err", ".log" })
        {
            // SP splits large reports into numbered segments (Import-{jobId}-1.err, -2.err, …);
            // reading only segment 1 left errors in later segments unattributed. Walk segments
            // until the first missing one.
            for (int segment = 1; segment <= 20; segment++)
            {
            var name = $"Import-{jobId}-{segment}{suffix}";
            try
            {
                var blob = metadataClient.GetBlobClient(name);

                byte[]? iv = null;
                try
                {
                    var props = await blob.GetPropertiesAsync();
                    if (props.Value.Metadata.TryGetValue("IV", out var ivB64) && !string.IsNullOrEmpty(ivB64))
                        iv = Convert.FromBase64String(ivB64);
                }
                catch (Azure.RequestFailedException ex) when (ex.Status == 404)
                {
                    // Blob not written by SP — stop walking segments for this suffix.
                    System.Diagnostics.Debug.WriteLine($"[SP-{suffix[1..]}] {name} not present (SP did not write it)");
                    break;
                }
                catch { /* 403: metadata read not permitted by SAS; still attempt download */ }

                using var ms = new MemoryStream();
                await blob.DownloadToAsync(ms);
                var cipherBytes = ms.ToArray();

                byte[] plain;
                if (iv != null)
                {
                    plain = AesDecrypt(cipherBytes, key, iv);
                }
                else if (cipherBytes.Length > 16)
                {
                    plain = AesDecrypt(cipherBytes[16..], key, cipherBytes[..16]);
                }
                else
                {
                    plain = cipherBytes;
                }

                var reportText = System.Text.Encoding.UTF8.GetString(plain);
                System.Diagnostics.Debug.WriteLine($"[SP-{suffix[1..]}] {reportText}");

                if (suffix == ".err")
                {
                    var lines = reportText.Split('\n')
                        .Select(l => l.Trim()).Where(l => l.Length > 0).ToList();

                    // Attribute each error line to its file: every line names the failed object's GUID,
                    // which the batch minted (FileId/ListItemId/StreamId are all registered). This is the
                    // authoritative failure list — live queue events can omit the GUID entirely.
                    if (attributeMap != null)
                    {
                        foreach (var line in lines.Where(l => l.Contains("[Error]", StringComparison.OrdinalIgnoreCase)))
                        {
                            foreach (System.Text.RegularExpressions.Match gm in GuidRegex.Matches(line))
                            {
                                if (attributeMap.TryGetValue(gm.Value, out var res)
                                    && res.Status == CopyStatus.Copying)
                                {
                                    res.Status       = CopyStatus.Failed;
                                    res.ErrorMessage = line;
                                    break;
                                }
                            }
                        }
                    }

                    // Surface the first few lines of SP's .err report into the activity feed so the
                    // actual failure reason is visible to the user immediately (not just in VS Debug
                    // Output). First segment only — later segments repeat the same error shapes.
                    if (activityLog != null && segment == 1)
                    {
                        foreach (var line in lines.Take(5))
                            activityLog.Report($"   {pfx}SP: {line}");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[SP-{suffix[1..]}] Cannot read {name}: {ex.Message}");
                break; // don't probe further segments after an unexpected read failure
            }
            } // end segment loop
        }
    }

    private static byte[] AesDecrypt(byte[] ciphertext, byte[] key, byte[] iv)
    {
        using var aes = System.Security.Cryptography.Aes.Create();
        aes.Key     = key;
        aes.IV      = iv;
        aes.Mode    = System.Security.Cryptography.CipherMode.CBC;
        aes.Padding = System.Security.Cryptography.PaddingMode.PKCS7;
        using var output = new MemoryStream();
        using var cs = new System.Security.Cryptography.CryptoStream(
            new MemoryStream(ciphertext), aes.CreateDecryptor(), System.Security.Cryptography.CryptoStreamMode.Read);
        cs.CopyTo(output);
        return output.ToArray();
    }
}
