using SharePointSmartCopy.Localization;
using System.Collections.Concurrent;
using System.IO;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// Independently re-scans a source location and a target location via fresh Graph calls (never
// reusing in-memory CopyResults) and compares them by relative path, for post-copy verification.
public sealed class VerificationReportService(SharePointService spService)
{
    // Mirrors CopyService/MigrationJobService's throttle-driven parallelism reporting.
    public event Action<int>? ParallelismChanged;

    public sealed record Result(
        List<ScannedFile> SourceFiles,
        List<ScannedFile> TargetFiles,
        List<ComparisonRow> Comparison,
        List<string> ScanErrors);

    // Reported as files are discovered on each side — kept separate (rather than one combined
    // count) so the displayed text can say exactly what it means: files found so far in the
    // source scan and files found so far in the target scan, never folders or file versions.
    public readonly record struct ScanProgress(int SourceFilesFound, int TargetFilesFound);

    public async Task<Result> RunAsync(
        IReadOnlyList<VerificationRoot> roots,
        int maxParallel,
        IProgress<string>? activityLog,
        IProgress<ScanProgress>? progress,
        CancellationToken ct,
        // Opt-in "Deep verify Office files" (see Docs/DEEP-VERIFY-PLAN.md). Callers must pass the
        // LIVE checkbox state here, not a settings re-read — this is the only gate for the whole
        // feature. Every candidate is deep-verified when this is on — no count cap or time budget.
        bool deepVerifyOffice = false,
        // The run repaired invalid names (NameSanitizer): the target holds the repaired names, so the source is compared under them.
        bool autoFixNames = false,
        // The files the run changed on purpose ("Fix links to copied content"): the same labels the source scan uses.
        IReadOnlyCollection<string>? linkFixedFiles = null)
    {
        int softStart = Math.Min(maxParallel, 8);
        using var controller = new AdaptiveParallelismController(maxParallel, softStart);
        controller.LimitChanged += n => ParallelismChanged?.Invoke(n);
        void onThrottle(TimeSpan delay, int _, int __, string? ___) => controller.StepDown(delay);
        spService.Throttled += onThrottle;

        // Without this, a throttle wait (up to 120s, observed recurring for over an hour on a
        // busy tenant) is completely silent — the scan-progress text only updates when a new file
        // is found, so a long Retry-After window is indistinguishable from a hang. Mirrors the
        // same "⚠ Graph throttled — waiting Ns" message and 5s dedup CopyService.ExecuteAsync
        // already uses for copy runs.
        // Named so it can be unsubscribed in the finally — an anonymous handler leaked once per
        // verification run onto the app-lifetime service (duplicate throttle lines on later runs,
        // plus closed HistoryDialog UI kept alive via the captured IProgress).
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

        try
        {
            var scanErrors = new ConcurrentBag<string>();
            int sourceCount = 0, targetCount = 0;

            // Reporting on every single file (up to ~240k dispatcher round-trips for a 120k-per-side
            // scan, now more concurrent than ever with the folder walk parallelized above) is exactly
            // the UI-freeze pattern CopyService already hit and fixed once for CopyResults — throttle
            // to a fixed cadence instead, plus one guaranteed final report so the displayed count is
            // never stale after a throttled-out update.
            var progressLock = new object();
            var lastReport   = DateTime.MinValue;
            var reportInterval = TimeSpan.FromMilliseconds(250);
            void ReportProgress(int s, int t)
            {
                if (progress == null) return;
                lock (progressLock)
                {
                    var now = DateTime.UtcNow;
                    if (now - lastReport < reportInterval) return;
                    lastReport = now;
                }
                progress.Report(new ScanProgress(s, t));
            }
            void BumpSource() => ReportProgress(Interlocked.Increment(ref sourceCount), targetCount);
            void BumpTarget() => ReportProgress(sourceCount, Interlocked.Increment(ref targetCount));

            // Source roots: de-duplicate by (drive, item) — the actual scan starting point.
            var sourceRoots = roots
                .Select(r => (r.SourceDriveId, r.SourceItemId, r.SourceName, r.IsFolder, r.IsLibrary))
                .Distinct()
                .ToList();

            // Target roots: TargetParentItemId is the library root, and TargetSubFolderPath is the
            // *destination container* the user picked in Step 2 — NOT the copied item's own path.
            // The copied item itself lands at TargetSubFolderPath/SourceName (File and Folder jobs
            // both get their own name appended there); a Library job's contents land directly under
            // TargetSubFolderPath with no wrapper name. NavigatePath is what we resolve-then-scan
            // from; BasePath is what the results get labeled with — matching the source side's
            // SourceName/"" labeling so the two scans' relative paths actually align for the join.
            string Repaired(string p) => autoFixNames ? NameSanitizer.FixFolderPath(p) : p;
            var targetRoots = roots
                .Select(r => new TargetRoot(
                    r.TargetDriveId,
                    r.TargetParentItemId,
                    Repaired(r.IsLibrary ? r.TargetSubFolderPath : CombinePath(r.TargetSubFolderPath, r.SourceName)),
                    Repaired(r.IsLibrary ? "" : r.SourceName),
                    r.IsFolder,
                    r.IsLibrary))
                .Distinct()
                .ToList();

            var sourceTask = ScanSourceRootsAsync(sourceRoots, controller, scanErrors, activityLog, BumpSource, ct);
            var targetTask = ScanTargetRootsAsync(targetRoots, controller, scanErrors, activityLog, BumpTarget, ct);
            await Task.WhenAll(sourceTask, targetTask);

            var sourceFiles = await sourceTask;
            var targetFiles = await targetTask;
            if (autoFixNames)
                // Same repair the copy applied, name by name, so a renamed file is matched to its copy instead of showing as missing.
                // (A name shortened because the whole path was too long is not reproduced here.)
                sourceFiles = sourceFiles.Select(f => f with { RelativePath = NameSanitizer.FixFolderPath(f.RelativePath), Name = NameSanitizer.FixSegment(f.Name) }).ToList();
            progress?.Report(new ScanProgress(sourceCount, targetCount)); // final tally, bypassing the throttle
            var (comparison, deepCandidates) = Merge(sourceFiles, targetFiles);
            if (linkFixedFiles is { Count: > 0 })
            {
                var fixedKeys = new HashSet<string>(linkFixedFiles.Select(k => autoFixNames ? NameSanitizer.FixFolderPath(k) : k), StringComparer.OrdinalIgnoreCase);
                foreach (var row in comparison.Where(r => fixedKeys.Contains(r.RelativePath) && r.Status is ComparisonStatus.ContentMismatch or ComparisonStatus.DateMismatch))
                {
                    row.Status = ComparisonStatus.Unverified;
                    row.Note = Loc.T("Svc_Ver_LinksFixedNote");
                }
                deepCandidates.RemoveAll(c => fixedKeys.Contains(c.Row.RelativePath));
            }

            if (deepVerifyOffice && deepCandidates.Count > 0)
                await RunDeepVerifyPassAsync(deepCandidates, controller, maxParallel, activityLog, ct);

            return new Result(sourceFiles, targetFiles, comparison, scanErrors.ToList());
        }
        finally
        {
            spService.Throttled -= onThrottle;
            if (onThrottleLog != null) spService.Throttled -= onThrottleLog;
        }
    }

    private async Task<List<ScannedFile>> ScanSourceRootsAsync(
        List<(string SourceDriveId, string SourceItemId, string SourceName, bool IsFolder, bool IsLibrary)> roots,
        AdaptiveParallelismController controller, ConcurrentBag<string> scanErrors,
        IProgress<string>? activityLog, Action bump, CancellationToken ct)
    {
        var results = new ConcurrentBag<ScannedFile>();
        await Task.WhenAll(roots.Select(async root =>
        {
            try
            {
                if (!root.IsFolder && !root.IsLibrary)
                {
                    // Plain single-file root — fetch directly, no recursion.
                    var single = await spService.GetFileForVerificationAsync(
                        root.SourceDriveId, root.SourceItemId, root.SourceName);
                    if (single != null) { results.Add(single); bump(); }
                    return;
                }

                var basePath = root.IsLibrary ? "" : root.SourceName;
                await foreach (var f in spService.EnumerateFilesWithMetadataAsync(
                    root.SourceDriveId, root.SourceItemId, basePath, controller, ct))
                {
                    results.Add(f);
                    bump();
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                scanErrors.Add(Loc.T("Svc_Ver_SrcScanErr", root.SourceName, ex.Message));
                activityLog?.Report(Loc.T("Svc_Ver_SrcScanLog", root.SourceName, ex.Message));
            }
        }));
        return results.ToList();
    }

    private sealed record TargetRoot(
        string DriveId, string ParentItemId, string NavigatePath, string BasePath, bool IsFolder, bool IsLibrary);

    private static string CombinePath(string basePath, string name) =>
        string.IsNullOrEmpty(basePath) ? name : $"{basePath}/{name}";

    private async Task<List<ScannedFile>> ScanTargetRootsAsync(
        List<TargetRoot> roots,
        AdaptiveParallelismController controller, ConcurrentBag<string> scanErrors,
        IProgress<string>? activityLog, Action bump, CancellationToken ct)
    {
        var results = new ConcurrentBag<ScannedFile>();
        await Task.WhenAll(roots.Select(async root =>
        {
            var label = string.IsNullOrEmpty(root.NavigatePath) ? Loc.T("Svc_Ver_LibraryRoot") : root.NavigatePath;
            try
            {
                // Navigate from the library root down to the actual copied item — TargetParentItemId
                // is never the item itself, so this resolution is required before scanning anything.
                string? scanRootId = string.IsNullOrEmpty(root.NavigatePath)
                    ? root.ParentItemId
                    : await spService.ResolveItemIdByPathAsync(root.DriveId, root.ParentItemId, root.NavigatePath);
                if (scanRootId == null)
                {
                    scanErrors.Add(Loc.T("Svc_Ver_TgtNotFound", label));
                    activityLog?.Report(Loc.T("Svc_Ver_TgtGone", label));
                    return;
                }

                if (!root.IsFolder && !root.IsLibrary)
                {
                    var single = await spService.GetFileForVerificationAsync(root.DriveId, scanRootId, root.BasePath);
                    if (single != null) { results.Add(single); bump(); }
                    return;
                }

                await foreach (var f in spService.EnumerateFilesWithMetadataAsync(
                    root.DriveId, scanRootId, root.BasePath, controller, ct))
                {
                    results.Add(f);
                    bump();
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                scanErrors.Add(Loc.T("Svc_Ver_TgtScanErr", label, ex.Message));
                activityLog?.Report(Loc.T("Svc_Ver_TgtScanLog", label, ex.Message));
            }
        }));
        return results.ToList();
    }

    // Office/OLE compound-document formats: SharePoint's backend re-serializes these independently
    // of content changes (indexing, thumbnails, co-authoring), so size/hash are unreliable — modified
    // date is used instead (see ComparisonStatus for the full rationale). Internal (not private) so
    // ExcelReportWriter can reuse the same list when deciding which raw value to display per row.
    // Despite the name, the combined set below also covers OneNote (see OneNoteExtensions) for a
    // related but distinct reason — different mechanism, same size/hash-unreliable symptom.
    //
    // Covers both container families used by Office applications, not just Word/Excel/PowerPoint's
    // primary document types:
    //   - Modern OOXML/ZIP-based: Word, Excel (including the binary-sheet .xlsb variant, which is
    //     still a ZIP with the same docProps/customXml parts), PowerPoint, and Visio, plus their
    //     templates and add-ins.
    //   - Legacy OLE Compound File Binary Format: the pre-2007 Word/Excel/PowerPoint/Visio formats,
    //     Outlook .msg, Publisher, and Project — all share the same OLE metadata-stream container
    //     that gets touched by SharePoint's background processing the same way OOXML's ZIP does.
    // Confirmed 2026-07-03: a real verification run showed 100% of ContentMismatch rows were legacy
    // .xls and .msg files with completely different hashes on both sides despite identical content —
    // the original list (modern OOXML only) was producing false positives for every legacy format.
    // Confirmed 2026-07-06: .xlsb (missing from the original OOXML list) showed the same false
    // ContentMismatch pattern — any Office container format not in this set will.
    //
    // Split into OOXML (ZIP-based) and OLE (compound-binary) so the opt-in deep-verify pass can
    // target OOXML only — OpcDeepComparer opens the file as a ZIP, which OLE formats aren't.
    internal static readonly HashSet<string> OoxmlExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        // Word
        ".docx", ".docm", ".dotx", ".dotm",
        // Excel, including the binary-sheet .xlsb variant (still a ZIP container with the same
        // docProps/customXml parts SharePoint rewrites)
        ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xlam",
        // PowerPoint
        ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam", ".sldx", ".sldm",
        // Visio
        ".vsdx", ".vsdm", ".vssx", ".vssm", ".vstx", ".vstm",
    };

    internal static readonly HashSet<string> OleExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        // Legacy binary Office formats (OLE Compound File Binary Format) — Word/Excel/PowerPoint
        ".doc", ".dot", ".xls", ".xlt", ".xla", ".ppt", ".pot", ".pps", ".ppa",
        // Legacy binary Office formats (OLE Compound File Binary Format) — Visio/Publisher/Project
        ".vsd", ".vst", ".vss", ".pub", ".mpp",
        // Other OLE-compound formats subject to the same background metadata churn
        ".msg"
    };

    // OneNote section/table-of-contents files: unlike the OOXML/OLE formats above, these aren't
    // touched by SharePoint's backend re-serialization — the churn comes from OneNote's own
    // MS-ONESTORE storage format and its client/server sync-and-consolidation behavior, which can
    // rewrite a section file's bytes with no logical content change. Different mechanism, same
    // false-positive symptom, so it was first given the same date-based fallback used for
    // OOXML/OLE. Confirmed 2026-07-21: .one files were showing ContentMismatch on size alone
    // despite the user confirming identical content — .one/.onetoc2 were previously in neither set
    // here.
    // Confirmed 2026-08-01: date turned out to be just as unreliable — a live verification run
    // showed every .one/.onetoc2 row's target Modified date landed at the copy's own run
    // timestamp, seconds apart across unrelated files, regardless of what PatchFileSystemDate had
    // set. OneNote's server-side consolidation re-stamps Modified when it rewrites a section's
    // bytes, unlike OOXML/OLE re-serialization which leaves Modified alone (see ClassifyMatch) —
    // so these extensions are reported Unverified instead of DateMismatch; see ClassifyMatch.
    internal static readonly HashSet<string> OneNoteExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".one", ".onetoc2",
    };

    internal static readonly HashSet<string> OfficeReserializedExtensions =
        new(OoxmlExtensions.Concat(OleExtensions).Concat(OneNoteExtensions), StringComparer.OrdinalIgnoreCase);

    // Absorbs clock/rounding differences (e.g. Migration API manifest timestamps) without masking
    // a genuine metadata-preservation failure.
    private static readonly TimeSpan DateMismatchTolerance = TimeSpan.FromSeconds(5);

    // A row whose cheap-tier signals disagreed (or were missing) on an OOXML file — a candidate
    // for the opt-in deep-verify pass, which needs both sides' DriveId/ItemId to download them.
    private sealed record DeepVerifyCandidate(ComparisonRow Row, ScannedFile Source, ScannedFile Target);

    private static (List<ComparisonRow> Rows, List<DeepVerifyCandidate> DeepVerifyCandidates) Merge(
        List<ScannedFile> sourceFiles, List<ScannedFile> targetFiles)
    {
        var targetByPath = new Dictionary<string, ScannedFile>(StringComparer.OrdinalIgnoreCase);
        foreach (var t in targetFiles) targetByPath.TryAdd(t.RelativePath, t);

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var rows = new List<ComparisonRow>();
        var candidates = new List<DeepVerifyCandidate>();

        foreach (var s in sourceFiles)
        {
            seen.Add(s.RelativePath);
            targetByPath.TryGetValue(s.RelativePath, out var t);
            var row = new ComparisonRow
            {
                RelativePath   = s.RelativePath,
                Status         = ClassifyMatch(s, t),
                SourceHash     = s.QuickXorHash,
                TargetHash     = t?.QuickXorHash,
                SourceModified = s.LastModified,
                TargetModified = t?.LastModified,
                SourceSize     = s.Size,
                TargetSize     = t?.Size
            };
            if (row.Status == ComparisonStatus.Unverified && t != null &&
                OneNoteExtensions.Contains(Path.GetExtension(s.RelativePath)))
            {
                row.Note = Loc.T("Svc_Ver_OneNoteNote");
            }
            rows.Add(row);

            // Candidates need both sides present (to download both) and an OOXML extension (the
            // deep comparer opens the file as a ZIP, which OLE formats aren't). Excludes the
            // trusted equal-hash fast path — those are never candidates, deep verify would just
            // re-confirm what the hash already proved.
            if (t != null && OoxmlExtensions.Contains(Path.GetExtension(s.RelativePath)) &&
                !(s.QuickXorHash != null && t.QuickXorHash != null &&
                  string.Equals(s.QuickXorHash, t.QuickXorHash, StringComparison.Ordinal)))
            {
                candidates.Add(new DeepVerifyCandidate(row, s, t));
            }
        }

        foreach (var t in targetFiles)
        {
            if (seen.Contains(t.RelativePath)) continue;
            rows.Add(new ComparisonRow
            {
                RelativePath   = t.RelativePath,
                Status         = ComparisonStatus.OnlyInTarget,
                TargetHash     = t.QuickXorHash,
                TargetModified = t.LastModified,
                TargetSize     = t.Size
            });
        }

        return (rows, candidates);
    }

    // Downloads both copies of each OOXML candidate and compares their content parts, ignoring the
    // parts SharePoint rewrites independently of content. See Docs/DEEP-VERIFY-PLAN.md §5.5.
    private async Task RunDeepVerifyPassAsync(
        List<DeepVerifyCandidate> candidates,
        AdaptiveParallelismController controller,
        int maxParallel,
        IProgress<string>? activityLog,
        CancellationToken ct)
    {
        // Per-file download size cap — a handful of pathologically huge mismatched files shouldn't
        // be able to exhaust memory. This doesn't shrink the run — it just marks that one file
        // NotComparable and moves on.
        const long SizeCapBytes = 250L * 1024 * 1024;

        activityLog?.Report(
            Loc.T("Svc_Ver_DeepNeeded", candidates.Count));

        // Both copies of a file are held in memory while they are compared, and unpacked part by part (hence twice the size), several files at a
        // time: the total is capped, so a run of large workbooks waits its turn instead of using up the computer's memory.
        var memory = new TransferMemoryBudget(1024L * 1024 * 1024);

        int attempted = 0, resolvedToMatch = 0, mismatched = 0, inconclusive = 0;

        var reportLock = new object();
        var lastReport = DateTimeOffset.MinValue;
        void ReportDeepProgress(int done, int total)
        {
            if (activityLog == null) return;
            lock (reportLock)
            {
                var now = DateTimeOffset.UtcNow;
                if (now - lastReport < TimeSpan.FromSeconds(3) && done < total) return;
                lastReport = now;
            }
            activityLog.Report(Loc.T("Svc_Ver_DeepProgress", done, total));
        }

        // The outer degree just needs to be high enough that AdaptiveParallelismController (not
        // this loop) is the real gate — same shape as the migration/copy pipelines elsewhere in
        // this app, which pair a fixed-width Parallel.ForEachAsync with an adaptive inner gate.
        await Parallel.ForEachAsync(candidates,
            new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, maxParallel), CancellationToken = ct },
            async (candidate, itemCt) =>
            {
                var charge = memory.ClampCharge(2 * ((candidate.Source.Size ?? 0) + (candidate.Target.Size ?? 0)));
                await memory.WaitAsync(charge, itemCt);
                try
                {
                await controller.WaitAsync(itemCt);
                try
                {
                    var (outcome, skipReason) = await DeepVerifyOneAsync(candidate, SizeCapBytes, itemCt);
                    ApplyDeepVerifyOutcome(candidate.Row, outcome, skipReason);
                    Interlocked.Increment(ref attempted);
                    switch (outcome.Result)
                    {
                        case OpcCompareResult.VolatileOnlyDifferences: Interlocked.Increment(ref resolvedToMatch); break;
                        case OpcCompareResult.ContentMismatch:         Interlocked.Increment(ref mismatched);      break;
                        case OpcCompareResult.NotComparable:           Interlocked.Increment(ref inconclusive);    break;
                    }
                }
                finally { controller.Release(); }
                }
                finally { memory.Release(charge); }

                ReportDeepProgress(attempted, candidates.Count);
            });

        activityLog?.Report(
            Loc.T("Svc_Ver_DeepDone", attempted) +
            (resolvedToMatch > 0 ? Loc.T("Svc_Ver_DeepDoneMatched", resolvedToMatch) : "") +
            (mismatched      > 0 ? Loc.T("Svc_Ver_DeepDoneMismatch", mismatched) : "") +
            (inconclusive    > 0 ? Loc.T("Svc_Ver_DeepDoneInconclusive", inconclusive) : ""));
    }

    private async Task<(OpcCompareOutcome Outcome, string? SkipReason)> DeepVerifyOneAsync(
        DeepVerifyCandidate candidate, long sizeCapBytes, CancellationToken ct)
    {
        if ((candidate.Source.Size ?? 0) > sizeCapBytes || (candidate.Target.Size ?? 0) > sizeCapBytes)
            return (new OpcCompareOutcome(OpcCompareResult.NotComparable, []),
                Loc.T("Svc_Ver_SizeCap", sizeCapBytes / (1024 * 1024)));

        try
        {
            using var sourceMs = new MemoryStream();
            using var targetMs = new MemoryStream();
            await Task.WhenAll(
                DownloadIntoAsync(candidate.Source.DriveId, candidate.Source.ItemId, sourceMs, ct),
                DownloadIntoAsync(candidate.Target.DriveId, candidate.Target.ItemId, targetMs, ct));
            sourceMs.Position = 0;
            targetMs.Position = 0;

            var outcome = OpcDeepComparer.Compare(sourceMs, targetMs);
            return (outcome, outcome.Result == OpcCompareResult.NotComparable
                ? Loc.T("Svc_Ver_NotOoxml")
                : null);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)   // a download that timed out included: that one file is inconclusive
        {
            return (new OpcCompareOutcome(OpcCompareResult.NotComparable, []), Loc.T("Svc_Ver_DownloadFailed", ex.Message));
        }
    }

    private async Task DownloadIntoAsync(string driveId, string itemId, Stream destination, CancellationToken ct)
    {
        using var stream = await spService.DownloadFileAsync(driveId, itemId, ct);
        await stream.CopyToAsync(destination, ct);
    }

    // Never downgrades the cheap-tier status just because deep verify couldn't reach a conclusion
    // (NotComparable) — that would destroy real information (e.g. a genuine DateMismatch) in favor
    // of a less informative result. Only a definite content verdict changes Status.
    private static void ApplyDeepVerifyOutcome(ComparisonRow row, OpcCompareOutcome outcome, string? skipReason)
    {
        switch (outcome.Result)
        {
            case OpcCompareResult.VolatileOnlyDifferences:
                if (row.Status == ComparisonStatus.DateMismatch)
                {
                    // The CONTENT is identical, but the cheap tier found the preserved Modified date
                    // wrong — a real metadata failure that content equality says nothing about.
                    // Promoting this to Match hid exactly that, so keep the status and say why.
                    row.Note = Loc.T("Svc_Ver_DeepVolatileDateKept");
                    break;
                }
                row.Status = ComparisonStatus.Match;
                row.Note   = Loc.T("Svc_Ver_DeepVolatile");
                break;
            case OpcCompareResult.ContentMismatch:
                row.Status = ComparisonStatus.ContentMismatch;
                row.Note   = outcome.DifferingParts.Count > 0
                    ? Loc.T("Svc_Ver_DeepDiffers", string.Join(", ", outcome.DifferingParts))
                    : Loc.T("Svc_Ver_DeepDiffersPlain");
                break;
            case OpcCompareResult.NotComparable:
                row.Note = Loc.T("Svc_Ver_DeepNoRun", skipReason ?? Loc.T("Svc_Ver_UnknownReason"));
                break;
        }
    }

    private static ComparisonStatus ClassifyMatch(ScannedFile s, ScannedFile? t)
    {
        if (t == null) return ComparisonStatus.OnlyInSource;

        bool hashesPresent = s.QuickXorHash != null && t.QuickXorHash != null;
        bool hashesEqual   = hashesPresent && string.Equals(s.QuickXorHash, t.QuickXorHash, StringComparison.Ordinal);

        if (OfficeReserializedExtensions.Contains(Path.GetExtension(s.RelativePath)))
        {
            // Equal hashes are always trustworthy — SharePoint didn't rewrite this one (common
            // for Migration API imports, which bypass the upload pipeline). Only a hash
            // DIFFERENCE is meaningless for these formats.
            if (hashesEqual) return ComparisonStatus.Match;

            // OneNote's consolidation doesn't just rewrite bytes — it re-stamps the item's own
            // Modified date too (confirmed 2026-08-01: target dates landed at the copy's own
            // timestamp regardless of what was patched in), so unlike the OOXML/OLE formats
            // above, date isn't a stable fallback signal here either. Neither hash nor date can
            // confirm or refute a genuine content difference for these files, so report
            // Unverified rather than a false-alarm DateMismatch.
            if (OneNoteExtensions.Contains(Path.GetExtension(s.RelativePath)))
                return ComparisonStatus.Unverified;

            // Sizes legitimately differ for re-serialized Office files, so size can't confirm a match —
            // but an EMPTY target for a non-empty source is never a re-serialization. Without this a
            // truncated / 0-byte target with a correctly stamped date passed as Match.
            if (s.Size is > 0 && t.Size == 0)
                return ComparisonStatus.ContentMismatch;

            // Otherwise modified date is the signal, since the app is already responsible for
            // preserving it onto the target. A missing date on either side is Unverified — the
            // old "call it Match" behavior let a 0-byte or corrupt Office file pass green.
            if (s.LastModified is not { } srcDate || t.LastModified is not { } tgtDate)
                return ComparisonStatus.Unverified;
            return (srcDate - tgtDate).Duration() <= DateMismatchTolerance
                ? ComparisonStatus.Match
                : ComparisonStatus.DateMismatch;
        }

        if (!hashesPresent)
        {
            // Graph returns null quickXorHash for a nontrivial share of items in listings.
            // Fall back to size before giving up; never report an unverifiable row as Match.
            if (s.Size is { } srcSize && t.Size is { } tgtSize)
                return srcSize == tgtSize ? ComparisonStatus.Match : ComparisonStatus.ContentMismatch;
            return ComparisonStatus.Unverified;
        }

        return hashesEqual
            ? ComparisonStatus.Match
            : ComparisonStatus.ContentMismatch;
    }
}
