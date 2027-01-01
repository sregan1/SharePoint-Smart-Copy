using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.IO;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

public class CopyService(SharePointService spService, MigrationJobService migrationJobService)
{
    // Fired when adaptive throttling changes the effective parallelism during a copy run.
    public event Action<int>? ParallelismChanged;
    // Raised for EVERY problem the folder-metadata pass meets (dates, people, permissions of a folder). That pass runs after the copy has
    // returned, so its problems used to reach only the activity log, and only the first few; the view model keeps them for the report.
    public event Action<string>? FolderIssueReported;

    // Per-target-folder snapshot of existing files (name -> id/modified), used by the Enhanced REST
    // Skip/IfNewer decision (see CopySingleFileAsync) instead of one GetFileInfoAsync Graph call PER
    // FILE. On an all-skip Copy-If-Newer re-run of 100k files that was 100k round trips for a
    // decision one per-folder listing already answers for every file in it — ~5,000 folders means
    // ~20x fewer calls. Reset per run (see ExecuteCoreAsync) since target state can change between
    // runs; the Lazy dedupes concurrent first-access races to the same folder into one Graph call,
    // matching the pattern _folderSegmentTasks already uses.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string,
        Lazy<Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>>> _folderSnapshotCache = new();

    // Files at or above this size are spilled to a temp file rather than buffered fully in memory.
    // Enhanced REST previously buffered EVERY file into a MemoryStream with no size gate at all —
    // unbounded per file, multiplied by maxParallel concurrent copies (the same OOM incident class
    // a large-file gate + memory budget were built for on the Migration API side, just never
    // ported to this engine). MemoryStream also caps at int.MaxValue, so a file over ~2 GB threw
    // "Stream was too long" here — even though MigrationJobService's own >2 GB error message tells
    // the user to retry with Enhanced REST. That advice did not actually work until this fix. An
    // unknown size is treated as large, the same defensive default the Migration API gate uses.
    private const long EnhancedRestLargeFileThresholdBytes = 100L * 1024 * 1024; // 100 MB

    // Bounds how many large files are buffered (spilled to disk) at once, independent of
    // maxParallel — mirrors MigrationJobService's largeFileGate/MaxConcurrentLargeFiles. Small
    // files never touch this gate. A plain field (not scoped per-run) is fine: the count always
    // returns to its max once every holder releases in its `finally`, so nothing needs resetting
    // between runs.
    private readonly SemaphoreSlim _largeFileGate = new(2);

    private static bool IsLargeForBuffering(long? knownSize) =>
        !knownSize.HasValue || knownSize.Value >= EnhancedRestLargeFileThresholdBytes;

    // knownSize presizes the in-memory buffer: letting a MemoryStream grow by doubling allocates about twice the file's size in
    // large-object-heap churn per transfer, which adds up with several downloads at once.
    private static Stream CreateTransferBuffer(bool spillToDisk, long? knownSize = null) =>
        spillToDisk
            // DeleteOnClose: the temp file is removed as soon as the caller's `using` disposes the
            // stream, including on an exception — no separate cleanup path needed.
            ? new FileStream(Path.GetTempFileName(), FileMode.Create, FileAccess.ReadWrite, FileShare.None,
                bufferSize: 81920, FileOptions.DeleteOnClose)
            : knownSize is > 0 and <= int.MaxValue ? new MemoryStream((int)knownSize.Value) : new MemoryStream();

    private Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>> GetOrBuildFolderSnapshotAsync(
        string driveId, string parentItemId)
    {
        var cacheKey = $"{driveId}|{parentItemId}";
        var d = driveId; var p = parentItemId;
        var lazy = _folderSnapshotCache.GetOrAdd(cacheKey,
            _ => new Lazy<Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>>(
                () => spService.FetchFolderItemsAsync(d, p),
                System.Threading.LazyThreadSafetyMode.ExecutionAndPublication));
        return AwaitOrEvict(cacheKey, lazy);
    }

    private async Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>> AwaitOrEvict(
        string cacheKey, Lazy<Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>> lazy)
    {
        try
        {
            return await lazy.Value;
        }
        catch
        {
            // Never cache a faulted resolution — a single transient failure would otherwise make
            // every remaining file in this folder, for the rest of the run, fall back as if the
            // folder were empty (Skip mode would then re-upload everything; IfNewer would too).
            _folderSnapshotCache.TryRemove(new KeyValuePair<string,
                Lazy<Task<Dictionary<string, (string ItemId, DateTimeOffset? Modified)>>>>(cacheKey, lazy));
            throw;
        }
    }

    // The public entry point: every setting is named (see CopyRunOptions). Forwards to the
    // implementation below, whose long positional signature is now private so a call site can't
    // silently drop or transpose an argument.
    public Task ExecuteAsync(
        IList<CopyJob> jobs,
        ObservableCollection<CopyResult> results,
        CopyRunOptions options,
        CancellationToken cancellationToken)
    {
        if (AdminPolicy.Current.Problem(options.OverwriteMode == OverwriteMode.Overwrite, options.CopyPermissions) is { } blocked)
            throw new InvalidOperationException(blocked);
        _autoFixNames = options.AutoFixNames;
        _incremental = options.Incremental;
        lock (_pendingDelta) _pendingDelta.Clear();
        lock (_sourceChanges) _sourceChanges.Clear();
        _onNamesFixed = options.OnNamesFixed;
        _onPreview = options.OnPreview;
        _previewFolders.Clear();
        _filter = options.Filter is { IsEmpty: false } f ? f : null;
        return ExecuteCoreImplAsync(
            jobs, results,
            options.OverwriteMode, options.CopyVersions, options.MaxParallel, options.MaxVersions, options.CopyMode,
            cancellationToken,
            onMetadataDone:        options.OnMetadataDone,
            copyCustomColumns:     options.CopyCustomColumns,
            columnMappings:        options.ColumnMappings,
            bulkFieldCache:        options.BulkFieldCache,
            copyPages:             options.CopyPages,
            remapPageWebPartUrls:  options.RemapPageWebPartUrls,
            preserveMetadata:      options.PreserveMetadata,
            copyPermissions:       options.CopyPermissions,
            permissionService:     options.PermissionService,
            permissionFlags:       options.PermissionFlags,
            preflightProgress:     options.PreflightProgress,
            activityLog:           options.ActivityLog,
            onFilePacked:          options.OnFilePacked,
            onFolderProgress:      options.OnFolderProgress,
            reapplyFolderMetadata: options.ReapplyFolderMetadata,
            sourceMetaCache:       options.SourceMetaCache,
            confirmPrecheckAsync:  options.ConfirmPrecheckAsync,
            onPrecheckDone:        options.OnPrecheckDone,
            precheckOnly:          options.PrecheckOnly);
    }

    // "Fix links to copied content": the address a copied item will have at the target, so a link to it can be pointed there.
    private static string LinkTargetUrl(CopyJob job, string folderPath, string name)
    {
        var origin = Uri.TryCreate(job.TargetSiteUrl, UriKind.Absolute, out var u) ? $"{u.Scheme}://{u.Host}" : string.Empty;
        var path = string.Join('/', new[] { job.TargetLibraryServerRelativeUrl.Trim('/'), folderPath.Trim('/'), name.Trim('/') }.Where(p => p.Length > 0));
        return origin + "/" + LinkMap.EncodePath(path);
    }

    // "Fix invalid names automatically" for the run in progress (set by ExecuteAsync). One CopyService runs one copy at a time.
    private bool _autoFixNames;
    private bool _incremental;

    // The change bookmarks this run produced, saved only when the run ends clean (CommitDeltaStates): a run with failures must not move the
    // bookmark, or what failed would never be listed again.
    private readonly List<(string Key, DeltaState State)> _pendingDelta = [];
    // What was deleted, renamed or moved at the source since the last run, for the report: the target is not changed.
    private readonly List<(CopyJob Job, string TargetFolder, SourceChange Change)> _sourceChanges = [];
    // Handed over once: a later run that stops before it reads anything must not report them again.
    public List<(CopyJob Job, string TargetFolder, SourceChange Change)> TakeSourceChanges()
    {
        lock (_sourceChanges) { var all = _sourceChanges.ToList(); _sourceChanges.Clear(); return all; }
    }
    public int PendingDeltaCount { get { lock (_pendingDelta) return _pendingDelta.Count; } }
    public int CommitDeltaStates()
    {
        List<(string Key, DeltaState State)> pending;
        lock (_pendingDelta) { pending = _pendingDelta.ToList(); _pendingDelta.Clear(); }
        return pending.Count(p => DeltaStateStore.Save(p.Key, p.State));
    }
    public void DiscardDeltaStates() { lock (_pendingDelta) _pendingDelta.Clear(); }

    private IProgress<int>? _onNamesFixed;
    private IProgress<CopyPreview>? _onPreview;
    // "Run pre-copy check": the target folders already listed for the preview (null = the folder does not exist yet).
    private readonly Dictionary<string, Dictionary<string, (string ItemId, DateTimeOffset? Modified)>?> _previewFolders = new(StringComparer.OrdinalIgnoreCase);

    // Is this file already at the target, and when was it last changed? Read-only; one listing per target folder.
    private async Task<(bool Exists, DateTimeOffset? Modified)> ExistingAtTargetAsync(CopyJob job, string folderPath, string name)
    {
        var key = $"{job.TargetDriveId}|{job.TargetParentItemId}|{folderPath}";
        if (!_previewFolders.TryGetValue(key, out var listing))
        {
            var folderId = string.IsNullOrEmpty(folderPath)
                ? job.TargetParentItemId
                : await spService.ResolveItemIdByPathAsync(job.TargetDriveId, job.TargetParentItemId, folderPath);
            listing = folderId == null ? null : await GetOrBuildFolderSnapshotAsync(job.TargetDriveId, folderId);
            _previewFolders[key] = listing;
        }
        return listing != null && listing.TryGetValue(name, out var existing) ? (true, existing.Modified) : (false, null);
    }
    // "Keep both": per target folder, the names already there plus the ones this run has handed out (so two incoming files never take the same new name).
    private readonly Dictionary<string, HashSet<string>> _keepBothNames = new(StringComparer.OrdinalIgnoreCase);

    // The name a file gets at the target under "Keep both": its own when nothing is there, else "name (1).ext", "name (2).ext" ... The scan is
    // one loop, so the names are handed out one at a time; the target folder is read once (the same cached listing the copy itself uses).
    private async Task<string> UniqueTargetNameAsync(CopyJob job, string folderPath, string name)
    {
        var key = $"{job.TargetDriveId}|{job.TargetParentItemId}|{folderPath}";
        if (!_keepBothNames.TryGetValue(key, out var used))
        {
            used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var folderId = string.IsNullOrEmpty(folderPath)
                ? job.TargetParentItemId
                : await spService.ResolveItemIdByPathAsync(job.TargetDriveId, job.TargetParentItemId, folderPath);
            if (folderId != null)
                foreach (var existing in (await GetOrBuildFolderSnapshotAsync(job.TargetDriveId, folderId)).Keys) used.Add(existing);
            _keepBothNames[key] = used;
        }
        var candidate = name;
        if (used.Contains(candidate))
        {
            var stem = System.IO.Path.GetFileNameWithoutExtension(name);
            var ext  = System.IO.Path.GetExtension(name);
            for (var n = 1; used.Contains(candidate); n++) candidate = $"{stem} ({n}){ext}";
        }
        used.Add(candidate);
        return candidate;
    }

    // "Fix invalid names": per target folder, the names this run has already given out. Two source names can repair to the same name ("report." and
    // "report", or two names that only differ by a character that is replaced), and the second copy would overwrite the first.
    private readonly Dictionary<string, HashSet<string>> _fixedNames = new(StringComparer.OrdinalIgnoreCase);
    private string ReserveFixedName(CopyJob job, string folderPath, string name)
    {
        var key = $"{job.TargetDriveId}|{job.TargetParentItemId}|{folderPath}";
        if (!_fixedNames.TryGetValue(key, out var used)) _fixedNames[key] = used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var candidate = name;
        if (used.Contains(candidate))
        {
            var stem = System.IO.Path.GetFileNameWithoutExtension(name);
            var ext  = System.IO.Path.GetExtension(name);
            for (var n = 1; used.Contains(candidate); n++) candidate = $"{stem} ({n}){ext}";
        }
        used.Add(candidate);
        return candidate;
    }

    private CopyFilter? _filter;   // "Only copy files that match" for the run in progress
    private string FixDir(string path) => _autoFixNames ? NameSanitizer.FixFolderPath(path) : path;

    private async Task ExecuteCoreImplAsync(
        IList<CopyJob> jobs,
        ObservableCollection<CopyResult> results,
        OverwriteMode overwriteMode,
        bool copyVersions,
        int maxParallel,
        int maxVersions,
        CopyMode copyMode,
        CancellationToken cancellationToken,
        IProgress<bool>? onMetadataDone = null,
        bool copyCustomColumns = false,
        List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        bool copyPages = false,
        bool remapPageWebPartUrls = true,
        bool preserveMetadata = true,
        bool copyPermissions = false,
        PermissionCopyService? permissionService = null,
        Dictionary<string, bool>? permissionFlags = null,
        IProgress<(int, int)>? preflightProgress = null,
        IProgress<string>? activityLog = null,
        IProgress<long>? onFilePacked = null,
        IProgress<(int done, int total)>? onFolderProgress = null,
        bool reapplyFolderMetadata = true,
        // Source Modified/Created/Editor/Author, bulk-read alongside bulkFieldCache (same
        // "{listId}:{itemId}" keys) — lets the Migration API custom-fields restamp reuse that
        // already-paid-for scan instead of a per-file GetFileMetadataAsync Graph call. Only
        // consulted in Migration API mode; falls back to a live per-file fetch on a cache miss.
        Dictionary<string, FileMetadata>? sourceMetaCache = null,
        Func<IReadOnlyList<PrecheckIssue>, Task<bool>>? confirmPrecheckAsync = null,
        IProgress<(int Checked, int Flagged)>? onPrecheckDone = null,
        bool precheckOnly = false)
    {
        // In SPMI mode the controller semaphore is never used as a download gate
        // (MigrationJobService has its own download controller). Suppress cosmetic step-downs.
        // Migration API engages whenever the mode is selected — independent of the Copy Versions
        // toggle. With versions off we copy current-only via the fast batched path (see maxVersions
        // translation below) rather than silently falling back to slow per-file REST.
        bool isMigrationMode = copyMode == CopyMode.MigrationApi;

        // A job whose target library address is not known (the picker had no server-relative path for it) used to make every later step
        // that builds "<library>/<file>" produce "/file": permissions, custom columns, System Account stamps and the imported-file check
        // all failed. Resolve it once per target library, here, and write it onto the jobs.
        var libraryUrlByDrive = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var unresolved in jobs.Where(j => string.IsNullOrEmpty(j.TargetLibraryServerRelativeUrl) && !string.IsNullOrEmpty(j.TargetDriveId)))
        {
            if (!libraryUrlByDrive.TryGetValue(unresolved.TargetDriveId, out var libUrl))
            {
                try { libUrl = await spService.GetLibraryServerRelativeUrlAsync(unresolved.TargetDriveId) ?? string.Empty; }
                catch (Exception ex) when (ex is not OperationCanceledException) { libUrl = string.Empty; }
                libraryUrlByDrive[unresolved.TargetDriveId] = libUrl;
            }
            if (libUrl.Length > 0) unresolved.TargetLibraryServerRelativeUrl = libUrl;
        }

        using var controller = new AdaptiveParallelismController(maxParallel);
        controller.LimitChanged += n => ParallelismChanged?.Invoke(n);
        if (activityLog != null && !isMigrationMode)
        {
            int lastLimit = maxParallel;
            controller.LimitChanged += n =>
            {
                bool down = n < lastLimit;
                lastLimit = n;
                activityLog.Report(down
                    ? Loc.T("Svc_ParDown", n, maxParallel)
                    : Loc.T("Svc_ParUp", n, maxParallel));
            };
        }
        void onThrottled(TimeSpan delay, int attempt, int max, string? reason)
        {
            if (!isMigrationMode) controller.StepDown(delay);
        }
        // Both handlers MUST come off in a finally: spService outlives this run, so any handler
        // left behind (the old code unsubscribed mid-body, skipped on exception, and never
        // unsubscribed the logging one at all) kept firing on later runs — duplicate throttle log
        // lines and StepDown calls into this run's disposed controller.
        Action<TimeSpan, int, int, string?>? onThrottleLog = null;
        spService.Throttled += onThrottled;
        if (activityLog != null)
        {
            var throttleLogLock  = new object();
            var lastThrottleLog  = DateTimeOffset.MinValue;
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
            await ExecuteCoreAsync();
        }
        catch
        {
            // The core threw (cancel during the scan, migration fatal, …) before it could hand
            // off to — or complete — the metadata phase. Without this, IsUpdatingMetadata stayed
            // true forever: wizard wedged on "updating metadata" and sleep prevention held until
            // app exit. Reporting false is safe: the fire-and-forget metadata pass only starts as
            // the core's final statement, so a throw here means it never started.
            onMetadataDone?.Report(false);
            throw;
        }
        finally
        {
            spService.Throttled -= onThrottled;
            if (onThrottleLog != null) spService.Throttled -= onThrottleLog;
        }
        return;

        async Task ExecuteCoreAsync()
        {
        // Target folder item IDs cached in a previous run go stale if folders were deleted or
        // renamed between runs — and a faulted entry must never poison a fresh run.
        spService.ResetFolderSegmentCache();
        spService.ResetColumnCache();
        _folderSnapshotCache.Clear();
        _keepBothNames.Clear(); _fixedNames.Clear();

        var allTasks  = new List<(CopyJob job, CopyResult result)>();

        // Empty folders (SourceFileEntry.IsEmptyFolder) are created directly in the scan loop below
        // and never become file jobs in allTasks — so the dirty-path set built from allTasks (further
        // down) never included them, and the separate folder-metadata pass then filtered them out as
        // "not touched this run", leaving them permanently stamped with today's date and the
        // migrating account regardless of preserved source metadata. Newly-created ones are recorded
        // here so their paths can be folded into that same dirty set.
        var newlyCreatedEmptyFolderPaths = new List<string>();
        // Every empty folder the scan saw (new or already there): the Migration API folder correction needs them too.
        var allEmptyFolderPaths = new List<string>();

        // Ordinary (non-special, non-root) folder IDENTITIES discovered by the scan for free — see
        // SourceFileEntry.IsFolder — captured here per top-level job (keyed by reference; CopyJob has
        // no custom Equals, so this is exact identity) instead of being rediscovered later by a
        // separate re-walk (Enhanced REST's old EnumerateFoldersAsync pass) or an ancestor "hopsUp"
        // derivation from a sample descendant FILE (SPMI's old scheme). Both engines still do their
        // own per-folder metadata+color fetch using these identities directly — what this eliminates
        // is the extra round trip(s) each engine previously needed just to FIND the right folder item
        // id in the first place (a full redundant tree walk for Enhanced REST; 1-3 parentReference
        // hops plus a ProgId probe per folder for SPMI).
        var scannedFoldersByJob = new Dictionary<CopyJob,
            List<(string driveId, string itemId, string relativePath)>>();

        // Pre-seeded rows (e.g. from a "select individual files" UI flow that creates placeholder
        // rows before the copy starts) are looked up by source path once per top-level job below.
        // Built once, O(n), instead of FindResult's old per-job linear scan of the whole (and
        // growing) results collection — O(n²) on a selection of many individual files.
        var resultsBySourcePath = new Dictionary<string, CopyResult>(StringComparer.Ordinal);
        foreach (var r in results)
            resultsBySourcePath.TryAdd(r.SourcePath, r);

        // Buffer new result rows and flush them to the bound collection in chunks. Adding tens of
        // thousands of rows one at a time via a *synchronous* Dispatcher.Invoke saturates the UI
        // thread and back-pressures enumeration — the progress display appears to "freeze" around
        // ~47k files on huge copies. Chunked async adds collapse 120k UI round-trips into a few
        // hundred and keep both the file listing and the window responsive.
        var pendingResults = new List<CopyResult>(256);
        // The deferred work below runs several items at once, so the buffer is only touched under this lock.
        var pendingLock = new object();
        void AddPending(CopyResult r) { lock (pendingLock) pendingResults.Add(r); }
        async Task FlushPendingResultsAsync()
        {
            CopyResult[] chunk;
            lock (pendingLock)
            {
                if (pendingResults.Count == 0) return;
                chunk = pendingResults.ToArray();
                pendingResults.Clear();
            }
            await System.Windows.Application.Current.Dispatcher.InvokeAsync(() =>
            {
                foreach (var r in chunk) results.Add(r);
            }).Task;
        }

        // Expansion-scoped adaptive gate for the source walk, same pattern as the pre-flight gate in
        // MigrationJobService: without it the walk either serialized (the old one-call-at-a-time
        // recursive enumeration — ~30 silent minutes on a 3,000-folder library) or would burst at a
        // fixed width straight back into a depleted throttle budget.
        const int ScanMaxParallelism = 8;
        using var scanController = new AdaptiveParallelismController(ScanMaxParallelism);

        // Diagnostic-only counters (added to investigate escalating scan-phase throttle waits —
        // see activity-20260803-093215.log): total time spent waiting out throttles and how many
        // throttle events fired during this scan, so the "throttle overhead" of a run is visible
        // in its own activity log instead of requiring after-the-fact log-timestamp arithmetic.
        var scanThrottleStatsLock = new object();
        int      scanThrottleEvents    = 0;
        TimeSpan scanThrottleWaitTotal = TimeSpan.Zero;
        void onScanThrottle(TimeSpan delay, int _, int __, string? ___)
        {
            scanController.StepDown(delay);
            lock (scanThrottleStatsLock)
            {
                scanThrottleEvents++;
                scanThrottleWaitTotal += delay;
            }
        }

        // Surfaces the scan's own concurrency ceiling alongside the generic "Graph throttled" log
        // line (which fires from a shared handler with no visibility into which phase/controller is
        // active) — without this, a log review can see THAT the tenant throttled but not whether the
        // scan's own step-down/restore logic is oscillating back into it. Same pattern already used
        // for the main controller (above) and for Analysis/Downloads/Uploads in MigrationJobService.
        if (activityLog != null)
        {
            int lastScanLimit = ScanMaxParallelism;
            scanController.LimitChanged += n =>
            {
                bool down = n < lastScanLimit;
                lastScanLimit = n;
                activityLog.Report(down
                    ? Loc.T("Svc_ScanConcDown", n, ScanMaxParallelism)
                    : Loc.T("Svc_ScanConcUp", n, ScanMaxParallelism));
            };
        }

        bool anyFolderJobs = jobs.Any(j => j.IsFolder);
        var scanStartTime = DateTimeOffset.UtcNow;
        if (anyFolderJobs)
            activityLog?.Report(Loc.T("Svc_ScanningSource"));
        int scannedFiles = 0;
        // Items the pre-copy name/path check refused (see FindDestinationNameProblem).
        var precheckIssues = new List<PrecheckIssue>();
        int precheckChecked = 0;   // how many files and folders were checked, shown in the status line
        int filteredCount = 0;     // files the "Only copy files that match" rules left out
        int keptBothCount = 0;     // files "Keep both" gave a new name because the target already had one
        int previewNew = 0, previewReplace = 0, previewSkip = 0;   // "Run pre-copy check": what each file would do
        int renamedCount = 0;      // items "Fix invalid names automatically" renamed (named in the verdict line)
        async Task ClassifyAsync(CopyJob job, string folderPath, string name, DateTimeOffset? sourceModified)
        {
            if (!precheckOnly) return;
            var (exists, targetModified) = await ExistingAtTargetAsync(job, folderPath, name);
            if (!exists) { previewNew++; return; }
            switch (overwriteMode)
            {
                case OverwriteMode.Overwrite: previewReplace++; break;
                case OverwriteMode.IfNewer:
                    if (sourceModified is { } sm && targetModified is { } tm && TimestampComparer.IsUpToDate(sm, tm)) previewSkip++; else previewReplace++;
                    break;
                default: previewSkip++; break;   // Skip (Keep both never gets here: the name is already a free one)
            }
        }
        string? CheckName(string libraryServerRelativeUrl, string relativeTargetPath)
        {
            precheckChecked++;
            return FindDestinationNameProblem(libraryServerRelativeUrl, relativeTargetPath);
        }
        // Work the scan used to do inline that WRITES to the target (native copy of a OneNote notebook,
        // creating an empty folder). It runs after the pre-copy check has been answered, so cancelling
        // at that prompt leaves the target untouched.
        var deferredScanWork = new List<Func<Task>>();
        // Creating empty folders is independent work (one existence check and one create each), so it runs several at a time after the
        // native copies, instead of 15,000 sequential calls for 3,000 empty folders five levels deep.
        var deferredEmptyFolderWork = new List<Func<Task>>();
        var lastScanReport = DateTimeOffset.UtcNow;

        // Graph's native /copy action has no overwrite concept — a same-named item at the target
        // just fails the copy outright (nameAlreadyExists). Overwrite clears it first; Skip/IfNewer
        // both leave an existing target alone (a folder-level "newer than" comparison isn't
        // meaningful the way a per-file one is, and this only affects the rare special-folder case).
        // The one it replaces is put back when the copy fails.  Null = left alone, it is there already.
        async Task<(string? Error, string? Warning)?> ReplaceNativeAsync(
            string srcDriveId, string srcItemId, string tgtDriveId, string tgtParentId, string name, string tgtSiteUrl)
        {
            if (overwriteMode != OverwriteMode.Overwrite && await spService.ChildExistsAsync(tgtDriveId, tgtParentId, name)) return null;
            // A Document Set needs its content type on the target library first (a clear message, not Graph's raw failure)
            var contentTypeProblem = await spService.EnsureDocumentSetContentTypeAsync(srcDriveId, srcItemId, tgtSiteUrl, tgtDriveId, cancellationToken);
            if (contentTypeProblem != null) return (contentTypeProblem, null);
            var original = overwriteMode == OverwriteMode.Overwrite
                ? await spService.RecycleFileIfExistsAsync(tgtDriveId, tgtParentId, name, cancellationToken) : null;
            try
            {
                var (error, warning) = await NativeCopyAsync(srcDriveId, srcItemId, tgtDriveId, tgtParentId, name);
                if (error != null) throw new InvalidOperationException(error);
                return (null, warning);
            }
            catch (Exception ex)
            {
                if (original == null) { if (ex is OperationCanceledException) throw; return (ex.Message, null); }
                // What the failed copy left under this name is in the way of the original.
                var restored = false;
                try
                {
                    await spService.DeleteChildIfExistsAsync(tgtDriveId, tgtParentId, name);
                    restored = await spService.RestoreRecycledFileAsync(original);
                }
                catch (Exception) { /* it stays in the recycle bin, and the row says so */ }
                if (restored && ex is OperationCanceledException) throw;
                return (Loc.T(restored ? "Svc_ReplaceFailedRestored" : "Svc_ReplaceFailedInBin", ex is OperationCanceledException ? Loc.T("Svc_Cancelled") : ex.Message), null);
            }
        }

        // A special container (Document Set, OneNote notebook) that already exists at the target on a re-run (Skip / If newer): the
        // native copy cannot merge into it, and skipping it whole lost every change inside (new or newer files, repairs to its own
        // dates and people). So it is walked like a plain folder instead, and the ordinary per-file and folder handling does the
        // rest. A container that is missing at the target still gets the native copy; Overwrite replaces it whole, as before.
        // Read-only check: nothing is written to the target during the scan.
        async Task<bool> TargetContainerExistsAsync(CopyJob copyJob, string relativePath)
        {
            if (overwriteMode == OverwriteMode.Overwrite) return false;
            var targetPath = FixDir(ComputeTargetFolderPath(relativePath, copyJob.SourceName, copyJob.IsLibrary, copyJob.TargetSubFolderPath));
            return await spService.ResolveItemIdByPathAsync(copyJob.TargetDriveId, copyJob.TargetParentItemId, targetPath) != null;
        }

        // "Copy only what changed": a first run reads everything (and keeps a bookmark of the source library), later runs read only the
        // changes after the bookmark. When the bookmark cannot be used (expired, the target folder is gone, the library changed) it reads
        // everything again, says so, and keeps a new bookmark.
        async IAsyncEnumerable<SharePointService.SourceFileEntry> ScanOrChangesAsync(
            CopyJob copyJob, [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken ct = default)
        {
            if (!_incremental)
            {
                await foreach (var plain in ScanEntriesAsync(copyJob, copyJob.SourceDriveId, copyJob.SourceItemId, "", ct)) yield return plain;
                yield break;
            }
            var targetFolder = FixDir(ComputeTargetFolderPath("", copyJob.SourceName, copyJob.IsLibrary, copyJob.TargetSubFolderPath));
            var key = DeltaStateStore.KeyFor(copyJob, targetFolder, _filter);
            string? rootId = null;
            try { rootId = copyJob.SourceItemId == "root" ? await spService.GetDriveRootIdAsync(copyJob.SourceDriveId, ct) : copyJob.SourceItemId; }
            catch (Exception ex) when (ex is not OperationCanceledException) { activityLog?.Report(Loc.T("Delta_Unavailable", ex.Message)); }

            var previous = rootId == null ? null : DeltaStateStore.Load(key);
            if (previous != null && previous.RootId != rootId) previous = null;
            if (previous != null && targetFolder.Length > 0
                && await spService.ResolveItemIdByPathAsync(copyJob.TargetDriveId, copyJob.TargetParentItemId, targetFolder) == null)
            {
                activityLog?.Report(Loc.T("Delta_TargetGone", targetFolder));
                previous = null;
            }
            // A library-root target cannot go missing, but it can be emptied: the last run copied files, so an empty target means a full read.
            else if (previous != null && targetFolder.Length == 0 && previous.Nodes.Count > 0)
            {
                bool targetEmpty;
                try { targetEmpty = await spService.IsFolderEmptyAsync(copyJob.TargetDriveId, copyJob.TargetParentItemId, ct); }
                catch (Exception ex) when (ex is not OperationCanceledException) { targetEmpty = false; }
                if (targetEmpty)
                {
                    activityLog?.Report(Loc.T("Delta_TargetGone", "/"));
                    previous = null;
                }
            }
            List<SharePointService.SourceFileEntry>? changes = null;
            var read = new DeltaReadResult();
            if (previous != null)
            {
                changes = await spService.ReadChangesAsync(copyJob.SourceDriveId, rootId!, previous, read, ct);
                if (read.MustRestart) { activityLog?.Report(Loc.T("Delta_Restart", read.RestartReason ?? string.Empty)); changes = null; }
            }
            if (changes != null)
            {
                activityLog?.Report(Loc.T("Delta_Changes", changes.Count, previous!.Saved.ToLocalTime().ToString("g")));
                if (read.DeletedAtSource > 0) activityLog?.Report(Loc.T("Delta_Deleted", read.DeletedAtSource));
                lock (_sourceChanges) _sourceChanges.AddRange(read.SourceChanges.Select(c => (copyJob, targetFolder, c)));
                foreach (var move in read.FolderMoves.Take(20)) activityLog?.Report(Loc.T("Delta_FolderMoved", move));
                if (read.FolderMoves.Count > 20) activityLog?.Report(Loc.T("Delta_FolderMovedMore", read.FolderMoves.Count - 20));
                // A folder that is new here is read in full (one that moved in is listed without its contents), then the changed files that
                // reading did not already cover.
                var walked = new HashSet<string>(StringComparer.Ordinal);
                var state = read.NewState!;
                var tracked = state.Nodes.Select(n => n.Id).ToHashSet(StringComparer.Ordinal);
                foreach (var folder in read.NewFolders)
                {
                    var entry = new SharePointService.SourceFileEntry(copyJob.SourceDriveId, folder.Id, folder.Name, folder.Path, folder.Modified,
                        IsFolder: true, Created: folder.Created, CreatedByEmail: folder.CreatedByEmail, ModifiedByEmail: folder.ModifiedByEmail);
                    // a notebook or Document Set is copied whole, unless it is at the target already (the same rule as in ScanEntriesAsync)
                    if (await spService.IsRootFolderSpecialContainerAsync(copyJob.SourceDriveId, folder.Id) && !await TargetContainerExistsAsync(copyJob, folder.Path))
                    {
                        yield return entry with { IsFolder = false, IsSpecialFolder = true };
                        continue;
                    }
                    yield return entry;
                    var inside = new List<(string Id, string Path, bool Folder)>();
                    await foreach (var e in ScanEntriesAsync(copyJob, copyJob.SourceDriveId, folder.Id, folder.Path, ct))
                    {
                        if (e.ErrorMessage == null && !string.IsNullOrEmpty(e.ItemId))
                        {
                            walked.Add(e.ItemId);
                            inside.Add((e.ItemId, e.RelativePath, e.IsFolder || e.IsEmptyFolder || e.IsSpecialFolder));
                        }
                        yield return e;
                    }
                    state.Nodes.AddRange(DeltaNodesFor(inside, folder.Path, folder.Id).Where(n => tracked.Add(n.Id)));
                }
                foreach (var change in changes)
                    if (!walked.Contains(change.ItemId)) yield return change;
                lock (_pendingDelta) _pendingDelta.Add((key, state));   // last: a read that stopped part-way must not move the bookmark
                yield break;
            }

            // everything is read; the bookmark is taken first, so what changes during the read is listed by the next run
            var bookmark = rootId == null ? null : await spService.GetLatestDeltaLinkAsync(copyJob.SourceDriveId, ct);
            var seen = new List<(string Id, string Path, bool Folder)>();
            var incomplete = false;
            await foreach (var e in ScanEntriesAsync(copyJob, copyJob.SourceDriveId, copyJob.SourceItemId, "", ct))
            {
                if (e.ErrorMessage != null) incomplete = true;
                else if (!string.IsNullOrEmpty(e.RelativePath) && !string.IsNullOrEmpty(e.ItemId))
                    seen.Add((e.ItemId, e.RelativePath, e.IsFolder || e.IsEmptyFolder || e.IsSpecialFolder));
                yield return e;
            }
            if (bookmark == null || rootId == null || incomplete)
            {
                activityLog?.Report(Loc.T("Delta_NoBookmarkSaved"));
                yield break;
            }
            var nodes = DeltaNodesFor(seen, string.Empty, rootId);
            lock (_pendingDelta) _pendingDelta.Add((key, new DeltaState { DeltaLink = bookmark, RootId = rootId, Saved = DateTimeOffset.UtcNow, Nodes = nodes }));
            activityLog?.Report(Loc.T("Delta_FirstRun"));
        }

        // The saved tree's entries for what a walk of basePath (whose id is baseId) returned.
        static List<DeltaNode> DeltaNodesFor(List<(string Id, string Path, bool Folder)> seen, string basePath, string baseId)
        {
            var idByPath = new Dictionary<string, string>(StringComparer.Ordinal) { [basePath] = baseId };
            foreach (var f in seen.Where(x => x.Folder)) idByPath[f.Path] = f.Id;
            var nodes = new List<DeltaNode>(seen.Count);
            var seenIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var (id, path, folder) in seen)
            {
                if (id == baseId || !seenIds.Add(id)) continue;   // an empty folder is scanned twice (folder entry + empty-folder entry)
                var slash = path.LastIndexOf('/');
                var parentPath = slash < 0 ? string.Empty : path[..slash];
                if (!idByPath.TryGetValue(parentPath, out var parentId)) continue;   // inside a container the walk did not open: not tracked
                nodes.Add(new DeltaNode { Id = id, Name = slash < 0 ? path : path[(slash + 1)..], Parent = parentId, Folder = folder });
            }
            return nodes;
        }

        // The source walk, with each special container that already exists at the target replaced by a plain-folder walk of its
        // contents (the container becomes an ordinary folder entry, so its own dates and people are repaired by the folder pass).
        async IAsyncEnumerable<SharePointService.SourceFileEntry> ScanEntriesAsync(
            CopyJob copyJob, string driveId, string rootItemId, string basePath,
            [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken ct = default)
        {
            await foreach (var entry in spService.EnumerateFilesForCopyAsync(driveId, rootItemId, basePath, scanController, ct))
            {
                if (entry.IsSpecialFolder && await TargetContainerExistsAsync(copyJob, entry.RelativePath))
                {
                    yield return entry with { IsSpecialFolder = false, IsFolder = true };
                    await foreach (var inner in ScanEntriesAsync(copyJob, entry.DriveId, entry.ItemId, entry.RelativePath, ct))
                        yield return inner;
                }
                else
                {
                    yield return entry;
                }
            }
        }

        // The native copy itself, then (Preserve metadata on) the dates and authors of the folder and everything inside it:
        // the native copy stamps all of them with the copy time and the running account. Version history rides along with the
        // copy when versions are being copied. A restore that falls short is a warning on a successful row, not a failure.
        async Task<(string? Error, string? Warning)> NativeCopyAsync(
            string srcDriveId, string srcItemId, string tgtDriveId, string tgtParentId, string name)
        {
            var error = await spService.CopyFolderNativeAsync(
                srcDriveId, srcItemId, tgtDriveId, tgtParentId, name, cancellationToken, includeVersionHistory: copyVersions);
            if (error != null || !preserveMetadata) return (error, null);
            try
            {
                var problems = await spService.RestoreNativeCopyMetadataAsync(
                    srcDriveId, srcItemId, tgtDriveId, tgtParentId, name, maxParallel, cancellationToken);
                return (null, problems.Count == 0 ? null
                    : Loc.T("Svc_NativeMetaPartial", name, problems.Count, string.Join("; ", problems.Take(3))));
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                return (null, Loc.T("Svc_NativeMetaPartial", name, 1, ex.Message));
            }
        }

        spService.Throttled += onScanThrottle;
        try
        {
            foreach (var job in jobs)
            {
                try
                {
                if (!job.IsFolder)
                {
                    // Every current caller pre-seeds `results` with a placeholder row for each
                    // directly-selected file before calling ExecuteAsync, so the TryGetValue branch
                    // is what actually runs today. But if a future caller doesn't, CreateResult(job)
                    // was previously added only to allTasks — never to pendingResults/results — so
                    // that file would copy successfully yet never appear in the grid or the saved
                    // report. Flushing it here closes that gap defensively.
                    bool hadExisting = resultsBySourcePath.TryGetValue(job.SourceDisplayPath, out var existingResult);
                    var result = hadExisting ? existingResult! : CreateResult(job);
                    if (!hadExisting)
                    {
                        AddPending(result);
                        if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                    }
                    // A file ticked on its own, and a site page, come without the dates and author the scan reads: read them, or the filter would let them through.
                    var direct = _filter != null && job.SourceModified == null ? await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId) : null;
                    if (_filter is { } directFilter && directFilter.ExcludeReason(job.SourceName, job.SourceModified ?? direct?.ModifiedDateTime, job.SourceSize ?? direct?.Size, job.SourceMetadata?.CreatedByEmail ?? direct?.CreatedByEmail) is { } directWhy)
                    {
                        result.Status       = CopyStatus.Skipped;
                        result.ErrorMessage = directWhy;
                        filteredCount++;
                        continue;
                    }
                    if (_autoFixNames)
                    {
                        var originalName = job.SourceName;
                        var originalDir  = job.TargetSubFolderPath;
                        var fixedDir     = NameSanitizer.FixFolderPath(job.TargetSubFolderPath);
                        var fixedName    = NameSanitizer.FixLeaf(job.SourceName, job.TargetLibraryServerRelativeUrl, fixedDir);
                        if (fixedName != originalName || fixedDir != originalDir)
                        {
                            // The target-side name lives on the job (the source is read by id), and the row says what it was.
                            job.SourceName          = fixedName;
                            job.TargetSubFolderPath = fixedDir;
                            result.FileName         = fixedName;
                            result.RenameNote       = Loc.T("Pre_RenamedFrom", originalDir.Length > 0 ? $"{originalDir}/{originalName}" : originalName);
                            result.ErrorMessage   ??= result.RenameNote;
                            activityLog?.Report(Loc.T("Pre_ItemRenamed", originalName, fixedName));
                        }
                    }
                    if (overwriteMode == OverwriteMode.KeepBoth && !job.IsPage)
                    {
                        var unique = await UniqueTargetNameAsync(job, job.TargetSubFolderPath, job.SourceName);
                        if (unique != job.SourceName)
                        {
                            result.RenameNote   = Loc.T("Res_KeptBoth", job.SourceName, unique);
                            result.ErrorMessage ??= result.RenameNote;
                            activityLog?.Report(Loc.T("Pre_ItemRenamed", job.SourceName, unique));
                            job.SourceName  = unique;
                            result.FileName = unique;
                            keptBothCount++;
                        }
                    }
                    await ClassifyAsync(job, job.TargetSubFolderPath, job.SourceName, job.SourceModified);
                    job.VerifyKey = job.SourceName;
                    if (LinkFixing.Enabled && await spService.GetItemWebUrlAsync(job.SourceDriveId, job.SourceItemId, cancellationToken) is { } directWebUrl)
                        LinkFixing.Map.AddItem(directWebUrl, LinkTargetUrl(job, job.TargetSubFolderPath, job.SourceName));
                    var directProblem = CheckName(
                        job.TargetLibraryServerRelativeUrl, $"{job.TargetSubFolderPath}/{job.SourceName}");
                    if (directProblem != null)
                    {
                        result.Status             = CopyStatus.Failed;
                        result.ErrorMessage       = directProblem;
                        result.IsPrecheckFlagged  = true;
                        precheckIssues.Add(new PrecheckIssue(job.SourceDisplayPath, job.TargetDisplayPath, directProblem));
                        activityLog?.Report(Loc.T("Pre_ItemFlagged", job.SourceDisplayPath, directProblem));
                        continue;
                    }
                    allTasks.Add((job, result));
                }
                else if (await spService.IsRootFolderSpecialContainerAsync(job.SourceDriveId, job.SourceItemId)
                         && !await TargetContainerExistsAsync(job, ""))
                {
                    // Under the repaired names, which are the ones just checked ("Fix invalid names automatically").
                    var rootName   = FixDir(job.SourceName);
                    var rootFolder = FixDir(job.TargetSubFolderPath);
                    var rootProblem = CheckName(
                        job.TargetLibraryServerRelativeUrl, $"{rootFolder}/{rootName}");
                    if (rootProblem != null)
                    {
                        AddPending(new CopyResult
                        {
                            FileName          = job.SourceName,
                            SourcePath        = job.SourceDisplayPath,
                            TargetPath        = job.TargetDisplayPath,
                            Status            = CopyStatus.Failed,
                            ErrorMessage      = rootProblem,
                            IsPrecheckFlagged = true
                        });
                        precheckIssues.Add(new PrecheckIssue(job.SourceDisplayPath, job.TargetDisplayPath, rootProblem));
                        activityLog?.Report(Loc.T("Pre_ItemFlagged", job.SourceDisplayPath, rootProblem));
                        continue;
                    }
                    // Deferred until the pre-copy check has been answered: this native copy writes to the
                    // target, so it must not run while the user can still cancel.
                    deferredScanWork.Add(async () =>
                    {
                    // The job's OWN root is the special folder (e.g. a notebook selected directly
                    // as the copy source, not discovered as a descendant during a walk) — the
                    // per-child check inside EnumerateFilesForCopyAsync never sees this case since
                    // the walk starts AT this item rather than encountering it as someone's child.
                    // Uses the same cheap package-facet/content-type check as that per-child path —
                    // not GetFolderProgIdAsync's REST probe, which used to run unconditionally on
                    // every directly-selected folder root (including plain, non-special ones) purely
                    // to learn "no" (observed 2026-07-21: this extra read against the SOURCE root was
                    // the suspected cause of the source folder showing an unexpected Modified By
                    // stamp — a plain-folder root has no reason to be probed for a ProgID at all).
                    var folderResult = new CopyResult
                    {
                        FileName   = rootName,
                        SourcePath = job.SourceDisplayPath,
                        TargetPath = job.TargetDisplayPath,
                        RenameNote = rootName == job.SourceName ? string.Empty : Loc.T("Pre_RenamedFrom", job.SourceName),
                        Status     = CopyStatus.Copying
                    };
                    AddPending(folderResult);
                    activityLog?.Report(Loc.T("Svc_NativeCopying", rootName));
                    try
                    {
                        var parentId = await spService.GetOrCreateFolderPathAsync(
                            job.TargetDriveId, job.TargetParentItemId, rootFolder);
                        if (await ReplaceNativeAsync(
                                job.SourceDriveId, job.SourceItemId, job.TargetDriveId, parentId, rootName, job.TargetSiteUrl) is not { } outcome)
                        {
                            folderResult.Status = CopyStatus.Skipped;
                            activityLog?.Report(Loc.T("Svc_SkippedExists", rootName));
                        }
                        else
                        {
                            var (copyError, copyWarning) = outcome;
                            folderResult.Status       = copyError == null ? CopyStatus.Success : CopyStatus.Failed;
                            folderResult.ErrorMessage = copyError ?? copyWarning ?? (folderResult.RenameNote is { Length: > 0 } renamed ? renamed : null);
                            activityLog?.Report(copyError == null
                                ? Loc.T("Svc_NativeDone", rootName)
                                : Loc.T("Svc_NativeFailedErr", rootName, copyError));
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        folderResult.Status       = CopyStatus.Cancelled;
                        folderResult.ErrorMessage = Loc.T("Svc_Cancelled");
                        throw;
                    }
                    catch (Exception ex) when (ex is not OperationCanceledException)
                    {
                        folderResult.Status       = CopyStatus.Failed;
                        folderResult.ErrorMessage = ex.Message;
                        activityLog?.Report(Loc.T("Svc_NativeFailedErr", job.SourceName, ex.Message));
                    }
                    await FlushPendingResultsAsync();
                    });
                }
                else
                {
                    // Seeded unconditionally (not lazily on the first IsFolder hit below) so a job
                    // whose walk finds files but ZERO subfolders — e.g. a single leaf folder with no
                    // nested directories — still gets an entry here. Without this, such a job was
                    // entirely absent from scannedFoldersByJob, so the ownKey loop further down (which
                    // iterates `foreach (var (folderJob, folders) in scannedFoldersByJob)`) never ran
                    // for it either, leaving the job's OWN top-level folder with no identity at all —
                    // not just a missing ancestor, but the job's actual root (confirmed 2026-08-04:
                    // a "java" folder holding 11 flat files, no subfolders, never appeared in
                    // scannedFolderIdentities even though it was the copy's own target).
                    var jobFolders = new List<(string driveId, string itemId, string relativePath)>();
                    scannedFoldersByJob[job] = jobFolders;

                    // Every file in the same source folder computes the IDENTICAL TargetSubFolderPath
                    // (see ComputeTargetSubFolder) — without this cache, a 250k-file/5,000-folder job
                    // allocates 250k separate-but-equal-content strings for a value that only has 5,000
                    // distinct contents. Keyed by the file's directory portion of relativePath, scoped
                    // to this top-level job (ComputeTargetSubFolder's other inputs are fixed per job).
                    var targetSubFolderCache = new Dictionary<string, string>(StringComparer.Ordinal);
                    string? linkSourceRoot = null;
                    if (LinkFixing.Enabled)
                    {
                        linkSourceRoot = await spService.GetItemWebUrlAsync(job.SourceDriveId, job.SourceItemId, cancellationToken);
                        if (linkSourceRoot != null)
                            LinkFixing.Map.AddFolder(linkSourceRoot, LinkTargetUrl(job, FixDir(ComputeTargetFolderPath("", job.SourceName, job.IsLibrary, job.TargetSubFolderPath)), string.Empty));
                    }

                    await foreach (var entry in ScanOrChangesAsync(job, cancellationToken))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var (driveId, itemId, name, relativePath) = (entry.DriveId, entry.ItemId, entry.Name, entry.RelativePath);

                        // A folder the walk could not list: one failed row for it, then the scan carries on with everything else.
                        if (entry.ErrorMessage != null)
                        {
                            var folderLabel = string.IsNullOrEmpty(relativePath) ? job.SourceName : relativePath;
                            AddPending(new CopyResult
                            {
                                FileName     = string.IsNullOrEmpty(name) ? folderLabel : name,
                                SourcePath   = string.IsNullOrEmpty(relativePath) ? job.SourceDisplayPath : $"{job.SourceDisplayPath}/{relativePath}",
                                TargetPath   = string.IsNullOrEmpty(relativePath) ? job.TargetDisplayPath : $"{job.TargetDisplayPath}/{relativePath}",
                                Status       = CopyStatus.Failed,
                                ErrorMessage = Loc.T("Svc_ScanFolderFailed", entry.ErrorMessage),
                            });
                            activityLog?.Report(Loc.T("Svc_ScanFolderFailed", $"{folderLabel}: {entry.ErrorMessage}"));
                            if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                            continue;
                        }

                        // Identity-only entry for an ordinary folder (see SourceFileEntry.IsFolder) —
                        // never creates a grid row or copy job here; just record its (driveId, itemId)
                        // for the folder-metadata passes further down (both engines), which still do
                        // their own per-folder metadata+color fetch — this only saves them from having
                        // to FIND the folder's item id themselves. Excluded from scannedFiles: counting
                        // it there inflated the "file(s) found" tally with folders that never become a
                        // grid row, so it drifted far ahead of the progress bar's real total (CopyResults.Count).
                        if (entry.IsFolder)
                        {
                            if (PathScope.Allows(job.IncludeOnlyPaths, relativePath) || PathScope.IsAncestor(job.IncludeOnlyPaths, relativePath))
                                jobFolders.Add((driveId, itemId, relativePath));
                            continue;
                        }

                        // "Choose what to copy" (Site scope): only the chosen folders and files of this library.
                        if (!PathScope.Allows(job.IncludeOnlyPaths, relativePath)) continue;

                        scannedFiles++;
                        if (DateTimeOffset.UtcNow - lastScanReport >= TimeSpan.FromSeconds(3))
                        {
                            lastScanReport = DateTimeOffset.UtcNow;
                            activityLog?.Report(Loc.T("Svc_ScanProgress", scannedFiles));
                        }

                        // Special folder (e.g. a OneNote notebook — see SourceFileEntry.IsSpecialFolder):
                        // copy it as a single native Graph operation right here in the scan loop rather
                        // than expanding it into per-file CopyJobs — SPMI/Enhanced REST would silently
                        // lose the property that makes it a notebook (see CopyFolderNativeAsync).
                        if (entry.IsSpecialFolder)
                        {
                            var parentSubFolder = FixDir(ComputeTargetSubFolder(
                                relativePath, job.SourceName, job.IsLibrary, job.TargetSubFolderPath));
                            var specialProblem = CheckName(
                                job.TargetLibraryServerRelativeUrl, $"{parentSubFolder}/{FixDir(name)}");
                            if (specialProblem != null)
                            {
                                var flaggedSpecial = new CopyResult
                                {
                                    FileName          = name,
                                    SourcePath        = $"{job.SourceDisplayPath}/{relativePath}",
                                    TargetPath        = $"{job.TargetDisplayPath}/{relativePath}",
                                    Status            = CopyStatus.Failed,
                                    ErrorMessage      = specialProblem,
                                    IsPrecheckFlagged = true
                                };
                                AddPending(flaggedSpecial);
                                precheckIssues.Add(new PrecheckIssue(flaggedSpecial.SourcePath, flaggedSpecial.TargetPath, specialProblem));
                                activityLog?.Report(Loc.T("Pre_ItemFlagged", flaggedSpecial.SourcePath, specialProblem));
                                if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                                continue;
                            }
                            // Deferred until the pre-copy check has been answered (see deferredScanWork).
                            var copyName = FixDir(name);   // the name just checked ("Fix invalid names automatically")
                            deferredScanWork.Add(async () =>
                            {
                            var folderResult = new CopyResult
                            {
                                FileName   = copyName,
                                RenameNote = copyName == name ? string.Empty : Loc.T("Pre_RenamedFrom", name),
                                SourcePath = $"{job.SourceDisplayPath}/{relativePath}",
                                TargetPath = $"{job.TargetDisplayPath}/{relativePath}",
                                Status     = CopyStatus.Copying
                            };
                            AddPending(folderResult);
                            activityLog?.Report(Loc.T("Svc_NativeCopying", name));
                            try
                            {
                                var parentId = await spService.GetOrCreateFolderPathAsync(
                                    job.TargetDriveId, job.TargetParentItemId, parentSubFolder);
                                if (await ReplaceNativeAsync(
                                        driveId, itemId, job.TargetDriveId, parentId, copyName, job.TargetSiteUrl) is not { } outcome)
                                {
                                    folderResult.Status = CopyStatus.Skipped;
                                    activityLog?.Report(Loc.T("Svc_SkippedExists", name));
                                }
                                else
                                {
                                    var (copyError, copyWarning) = outcome;
                                    folderResult.Status       = copyError == null ? CopyStatus.Success : CopyStatus.Failed;
                                    folderResult.ErrorMessage = copyError ?? copyWarning ?? (folderResult.RenameNote is { Length: > 0 } renamed ? renamed : null);
                                    activityLog?.Report(copyError == null
                                        ? Loc.T("Svc_NativeDone", name)
                                        : Loc.T("Svc_NativeFailedErr", name, copyError));
                                }
                            }
                            catch (OperationCanceledException)
                            {
                                folderResult.Status       = CopyStatus.Cancelled;
                                folderResult.ErrorMessage = Loc.T("Svc_Cancelled");
                                throw;
                            }
                            catch (Exception ex) when (ex is not OperationCanceledException)
                            {
                                folderResult.Status       = CopyStatus.Failed;
                                folderResult.ErrorMessage = ex.Message;
                                activityLog?.Report(Loc.T("Svc_NativeFailedErr", name, ex.Message));
                            }
                            if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                            });
                            continue;
                        }

                        // A folder with no files anywhere in its subtree (see SourceFileEntry.IsEmptyFolder) —
                        // nothing else would ever create it at the target, since every other entry only
                        // provisions its ancestor chain as a side effect of copying an actual file.
                        if (entry.IsEmptyFolder)
                        {
                            var displayName = string.IsNullOrEmpty(relativePath) ? job.SourceName : name;
                            var emptyFolderTarget = FixDir(ComputeTargetFolderPath(
                                relativePath, job.SourceName, job.IsLibrary, job.TargetSubFolderPath));
                            var emptyFolderProblem = CheckName(
                                job.TargetLibraryServerRelativeUrl, emptyFolderTarget);
                            if (emptyFolderProblem != null)
                            {
                                var flagged = new CopyResult
                                {
                                    FileName     = displayName,
                                    SourcePath   = string.IsNullOrEmpty(relativePath)
                                        ? job.SourceDisplayPath : $"{job.SourceDisplayPath}/{relativePath}",
                                    TargetPath   = string.IsNullOrEmpty(relativePath)
                                        ? job.TargetDisplayPath : $"{job.TargetDisplayPath}/{relativePath}",
                                    Status            = CopyStatus.Failed,
                                    ErrorMessage      = emptyFolderProblem,
                                    IsPrecheckFlagged = true
                                };
                                AddPending(flagged);
                                precheckIssues.Add(new PrecheckIssue(flagged.SourcePath, flagged.TargetPath, emptyFolderProblem));
                                activityLog?.Report(Loc.T("Pre_ItemFlagged", flagged.SourcePath, emptyFolderProblem));
                                if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                                continue;
                            }
                            allEmptyFolderPaths.Add(emptyFolderTarget);
                            // Creating the folder is deferred until the pre-copy check has been answered.
                            deferredEmptyFolderWork.Add(async () =>
                            {
                            var folderResult = new CopyResult
                            {
                                FileName   = displayName,
                                SourcePath = string.IsNullOrEmpty(relativePath)
                                    ? job.SourceDisplayPath : $"{job.SourceDisplayPath}/{relativePath}",
                                TargetPath = string.IsNullOrEmpty(relativePath)
                                    ? job.TargetDisplayPath : $"{job.TargetDisplayPath}/{relativePath}",
                                Status     = CopyStatus.Copying
                            };
                            AddPending(folderResult);
                            try
                            {
                                // Unconditionally calling GetOrCreateFolderPathAsync (a get-OR-create) used to
                                // report Success on every run regardless of whether the folder already existed
                                // — on an otherwise fully up-to-date re-run, every empty folder in the source
                                // still showed as a fresh "Success", with no way to tell it apart from a real
                                // creation. Check existence first (the same read-only path-walk verification
                                // already uses) so an already-there folder reports Skipped, matching how every
                                // other already-exists case in this file is reported.
                                var existingId = await spService.ResolveItemIdByPathAsync(
                                    job.TargetDriveId, job.TargetParentItemId, emptyFolderTarget);
                                if (existingId != null)
                                {
                                    folderResult.Status = CopyStatus.Skipped;
                                    activityLog?.Report(Loc.T("Svc_SkippedExists", displayName));
                                }
                                else
                                {
                                    await spService.GetOrCreateFolderPathAsync(
                                        job.TargetDriveId, job.TargetParentItemId, emptyFolderTarget);
                                    folderResult.Status = CopyStatus.Success;
                                    lock (newlyCreatedEmptyFolderPaths) newlyCreatedEmptyFolderPaths.Add(emptyFolderTarget);
                                }
                            }
                            catch (OperationCanceledException)
                            {
                                folderResult.Status       = CopyStatus.Cancelled;
                                folderResult.ErrorMessage = Loc.T("Svc_Cancelled");
                                throw;
                            }
                            catch (Exception ex) when (ex is not OperationCanceledException)
                            {
                                folderResult.Status       = CopyStatus.Failed;
                                folderResult.ErrorMessage = ex.Message;
                                activityLog?.Report(Loc.T("Svc_EmptyFolderFailed", displayName, ex.Message));
                            }
                            if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                            });
                            continue;
                        }

                        if (_filter is { } fileFilter && fileFilter.ExcludeReason(name, entry.Modified, entry.Size, entry.Meta?.CreatedByEmail ?? entry.CreatedByEmail) != null)
                        {
                            filteredCount++;
                            continue;
                        }
                        var fileDirKey = System.IO.Path.GetDirectoryName(relativePath)?.Replace('\\', '/') ?? string.Empty;
                        if (!targetSubFolderCache.TryGetValue(fileDirKey, out var targetSubFolder))
                        {
                            targetSubFolder = FixDir(ComputeTargetSubFolder(
                                relativePath, job.SourceName, job.IsLibrary, job.TargetSubFolderPath));
                            targetSubFolderCache[fileDirKey] = targetSubFolder;
                        }
                        // The folder path above is already repaired; the file's own name is repaired here (and shortened if the whole path
                        // would pass 400). The row keeps the repaired name, and says what the file was called.
                        var rawSubFolder = System.IO.Path.GetDirectoryName(relativePath)?.Replace('\\', '/') ?? string.Empty;
                        var sourceName   = name;
                        if (_autoFixNames && !copyPages) name = NameSanitizer.FixLeaf(name, job.TargetLibraryServerRelativeUrl, targetSubFolder);
                        if (_autoFixNames && !copyPages) name = ReserveFixedName(job, targetSubFolder, name);   // two names that repair alike must not overwrite each other
                        var keptBothFrom = name;
                        if (overwriteMode == OverwriteMode.KeepBoth && !copyPages) name = await UniqueTargetNameAsync(job, targetSubFolder, name);
                        var fileProblem = CheckName(
                            job.TargetLibraryServerRelativeUrl, $"{targetSubFolder}/{name}");
                        if (fileProblem != null)
                        {
                            var flagged = new CopyResult
                            {
                                FileName     = name,
                                SourcePath   = $"{job.SourceDisplayPath}/{relativePath}",
                                TargetPath   = $"{job.TargetDisplayPath}/{relativePath}",
                                Status            = CopyStatus.Failed,
                                ErrorMessage      = fileProblem,
                                IsPrecheckFlagged = true
                            };
                            AddPending(flagged);
                            precheckIssues.Add(new PrecheckIssue(flagged.SourcePath, flagged.TargetPath, fileProblem));
                            activityLog?.Report(Loc.T("Pre_ItemFlagged", flagged.SourcePath, fileProblem));
                            if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                            continue;
                        }
                        await ClassifyAsync(job, targetSubFolder, name, entry.Modified);
                        if (linkSourceRoot != null) LinkFixing.Map.AddItem($"{linkSourceRoot.TrimEnd('/')}/{relativePath}", LinkTargetUrl(job, targetSubFolder, name));
                        var fileJob = new CopyJob
                        {
                            VerifyKey                      = job.IsLibrary ? relativePath : $"{job.SourceName}/{relativePath}",
                            SourceDriveId                  = driveId,
                            SourceItemId                   = itemId,
                            SourceName                     = name,
                            SourceModified                 = entry.Modified,
                            SourceSize                     = entry.Size,
                            SourceMetadata                 = entry.Meta,
                            SourceSiteUrl                  = job.SourceSiteUrl,
                            SourceDisplayPath              = $"{job.SourceDisplayPath}/{relativePath}",
                            TargetDriveId                  = job.TargetDriveId,
                            TargetParentItemId             = job.TargetParentItemId,
                            TargetSiteId                   = job.TargetSiteId,
                            TargetSiteUrl                  = job.TargetSiteUrl,
                            TargetSubFolderPath            = targetSubFolder,
                            TargetLibraryServerRelativeUrl = job.TargetLibraryServerRelativeUrl,
                            TargetDisplayPath              = $"{job.TargetDisplayPath}/{relativePath}",
                            // the Site Pages library can hold other files too (a picture, say): those are copied as files
                            IsPage                         = copyPages && name.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase),
                            IsFolder                       = false
                        };

                        var result = new CopyResult
                        {
                            FileName   = name,
                            SourcePath = fileJob.SourceDisplayPath,
                            TargetPath = fileJob.TargetDisplayPath
                        };
                        if (name != keptBothFrom)
                        {
                            result.RenameNote   = Loc.T("Res_KeptBoth", keptBothFrom, name);
                            result.ErrorMessage ??= result.RenameNote;
                            activityLog?.Report(Loc.T("Pre_ItemRenamed", $"{fileJob.SourceDisplayPath}", $"{targetSubFolder}/{name}"));
                            keptBothCount++;
                        }
                        else if (_autoFixNames && (name != sourceName || targetSubFolder != ComputeTargetSubFolder(relativePath, job.SourceName, job.IsLibrary, job.TargetSubFolderPath)))
                        {
                            result.RenameNote = Loc.T("Pre_RenamedFrom", $"{ComputeTargetSubFolder(relativePath, job.SourceName, job.IsLibrary, job.TargetSubFolderPath)}/{sourceName}".TrimStart('/'));
                            result.ErrorMessage ??= result.RenameNote;
                            activityLog?.Report(Loc.T("Pre_ItemRenamed", $"{fileJob.SourceDisplayPath}", $"{targetSubFolder}/{name}"));
                            renamedCount++;
                        }

                        AddPending(result);
                        allTasks.Add((fileJob, result));
                        if (pendingResults.Count >= 200) await FlushPendingResultsAsync();
                    }
                }
                }
                // One selected item that cannot be read (deleted since it was selected, no access) is one failed row; the others are still
                // copied. It used to end the whole run, with the items already read never copied.
                catch (Exception ex) when (!precheckOnly && !cancellationToken.IsCancellationRequested)
                {
                    var message = Loc.T("Svc_RootFailed", ex.Message);
                    if (job.IsFolder || !resultsBySourcePath.TryGetValue(job.SourceDisplayPath, out var failedRow))
                        AddPending(failedRow = new CopyResult { FileName = job.SourceName, SourcePath = job.SourceDisplayPath, TargetPath = job.TargetDisplayPath });
                    failedRow.Status       = CopyStatus.Failed;
                    failedRow.ErrorMessage = message;
                    activityLog?.Report($"{job.SourceName}: {message}");
                }
            }
        }
        finally
        {
            spService.Throttled -= onScanThrottle;
        }
        if (anyFolderJobs)
        {
            var scanElapsed = DateTimeOffset.UtcNow - scanStartTime;
            int      throttleEvents;
            TimeSpan throttleWaitTotal;
            lock (scanThrottleStatsLock) { throttleEvents = scanThrottleEvents; throttleWaitTotal = scanThrottleWaitTotal; }
            // Overhead ratio = fraction of the scan's wall-clock time spent waiting out throttles —
            // a coarse but immediate signal of whether it's worth tuning scan concurrency/backoff at
            // all, without needing an external log-timestamp analysis after the fact.
            var overheadRatio = scanElapsed > TimeSpan.Zero
                ? throttleWaitTotal.TotalSeconds / scanElapsed.TotalSeconds : 0;
            activityLog?.Report(Loc.T("Svc_ScanComplete", scannedFiles, scanElapsed.TotalSeconds)
                + (throttleEvents > 0
                    ? " " + Loc.T("Svc_ScanThrottleInfo", throttleEvents, throttleWaitTotal.TotalSeconds, overheadRatio)
                    : ""));
        }
        await FlushPendingResultsAsync();
        onPrecheckDone?.Report((precheckChecked, precheckIssues.Count));
        if (keptBothCount > 0) activityLog?.Report(Loc.T("Res_KeptBothCount", keptBothCount));
        if (_filter != null && filteredCount > 0)
            activityLog?.Report(Loc.T("Flt_LeftOut", filteredCount, _filter.Describe()));
        if (_autoFixNames)
        {
            _onNamesFixed?.Report(renamedCount);
            if (renamedCount > 0) activityLog?.Report(Loc.T("Pre_NamesFixed", renamedCount));
        }

        // "Run pre-copy check": the verdict is all that was asked for. The caller shows the flagged items (its callback answers nothing
        // that matters here); nothing is written, and the copy below never starts.
        if (precheckOnly)
        {
            _onPreview?.Report(new CopyPreview(precheckChecked, precheckIssues.Count, previewNew + keptBothCount, previewReplace, previewSkip, keptBothCount, renamedCount, filteredCount));
            activityLog?.Report(precheckIssues.Count == 0 ? Loc.T("Pre_Passed") : Loc.T("Pre_Flagged", precheckIssues.Count));
            if (precheckIssues.Count > 0 && confirmPrecheckAsync != null) await confirmPrecheckAsync(precheckIssues);
            return;
        }

        // Pre-copy check verdict. Nothing has been written to the target yet (see deferredScanWork), so
        // this is the last point where the user can still back out cleanly.
        if (precheckIssues.Count == 0)
        {
            activityLog?.Report(Loc.T("Pre_Passed"));
        }
        else
        {
            activityLog?.Report(Loc.T("Pre_Flagged", precheckIssues.Count));
            // No callback (the harness, Teams): carry on, the flagged items simply stay uncopied.
            if (confirmPrecheckAsync != null && !await confirmPrecheckAsync(precheckIssues))
            {
                activityLog?.Report(Loc.T("Pre_CancelledByUser"));
                // Never attempted: mark them Cancelled (not Skipped), same as a stop mid-run.
                foreach (var (_, notStarted) in allTasks)
                {
                    notStarted.Status       = CopyStatus.Cancelled;
                    notStarted.ErrorMessage = Loc.T("Pre_NotAttempted");
                }
                await FlushPendingResultsAsync();
                throw new OperationCanceledException();
            }
        }

        foreach (var work in deferredScanWork)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await work();
        }
        if (deferredEmptyFolderWork.Count > 0)
        {
            // Throttle-aware: it soft-starts and steps down on a 429, like the metadata passes.
            using var emptyFolderGate = spService.CreateThrottleAwareGate(Math.Min(Math.Max(1, maxParallel), 6), 2);
            void onEmptyFolderThrottle(TimeSpan delay, int __, int ___, string? ____) => emptyFolderGate.StepDown(delay);
            spService.Throttled += onEmptyFolderThrottle;
            try
            {
                await Parallel.ForEachAsync(deferredEmptyFolderWork,
                    new ParallelOptions { MaxDegreeOfParallelism = Math.Min(Math.Max(1, maxParallel), 6), CancellationToken = cancellationToken },
                    async (work, ct) =>
                    {
                        await emptyFolderGate.WaitAsync(ct);
                        try { await work(); }
                        finally { emptyFolderGate.Release(); }
                    });
            }
            finally { spService.Throttled -= onEmptyFolderThrottle; }
        }
        await FlushPendingResultsAsync();

        // Flattens scannedFoldersByJob into the SAME key shape SPMI's folder-metadata correction
        // already keys by (TargetSubFolderPath.Trim('/') — see MigrationJobService's directFolderGroups):
        // ComputeTargetFolderPath treats a folder's own relativePath exactly like a hypothetical file
        // living directly inside it, which is the same computation a file job's TargetSubFolderPath
        // already uses (ComputeTargetSubFolder) — so keys from both sources line up. Passed to
        // MigrationJobService so it can skip its ancestor "hopsUp" derivation entirely and go straight
        // to the folder's real item id.
        var scannedFolderIdentities = new Dictionary<string, (string driveId, string itemId)>(StringComparer.OrdinalIgnoreCase);
        foreach (var (folderJob, folders) in scannedFoldersByJob)
        {
            // WalkFilesForCopyAsync only emits an IsFolder entry for folders it discovers as
            // CHILDREN of something else — the folder it was actually asked to walk (the job's own
            // top-level folder) never appears in `folders` at all. Without this, that one folder is
            // absent from scannedFolderIdentities, so MigrationJobService can never fetch its real
            // date/author and it falls back to the manifest's 2000-01-01 placeholder (renders as
            // "Dec 31, 1999" locally) — even though every descendant folder gets its real metadata.
            // Not needed for a library job: the library root is a separate concern, keyed by ""
            // and fetched directly in MigrationJobService.
            if (!folderJob.IsLibrary)
            {
                var ownKey = FixDir(ComputeTargetFolderPath(
                    "", folderJob.SourceName, folderJob.IsLibrary, folderJob.TargetSubFolderPath)).Trim('/');
                if (ownKey.Length > 0)
                    scannedFolderIdentities[ownKey] = (folderJob.SourceDriveId, folderJob.SourceItemId);
            }
            foreach (var (driveId, itemId, relativePath) in folders)
            {
                var key = FixDir(ComputeTargetFolderPath(
                    relativePath, folderJob.SourceName, folderJob.IsLibrary, folderJob.TargetSubFolderPath)).Trim('/');
                if (key.Length > 0) scannedFolderIdentities[key] = (driveId, itemId);
            }
        }

        if (copyMode == CopyMode.MigrationApi)
        {
            // Mode A: batch all files into migration jobs. When Copy Versions is off, callers pass
            // maxVersions = 0; the Migration path reads 0 as "all versions", so translate it to 1
            // (current version only) to honor the toggle. With versions on, maxVersions is already
            // the intended cap (and 0 there legitimately means "all versions").
            int migrationMaxVersions = copyVersions ? maxVersions : 1;
            // The SPMI manifest no longer carries per-item <Fields> (standalone SPListItem objects
            // caused "Missing file info" import failures — see MigrationPackageBuilder), so custom
            // column values can't be applied as part of the import itself. Instead they're applied
            // in a REST post-import pass below, the same mechanism Enhanced REST mode uses per file.
            await migrationJobService.ExecuteAsync(allTasks, overwriteMode, migrationMaxVersions, maxParallel, cancellationToken,
                copyCustomColumns, columnMappings, bulkFieldCache, preflightProgress, activityLog, onFilePacked,
                reapplyFolderMetadata: preserveMetadata && reapplyFolderMetadata && _filter == null,
                scannedFolderIdentities: scannedFolderIdentities,
                emptyFolderKeys: allEmptyFolderPaths,
                onFolderIssue: (path, what, why) => FolderIssueReported?.Invoke(Loc.T("Svc_FolderIssue", path, what, why)));

            // Permissions: run after the migration job completes so the target items exist.
            // We can't use Graph item IDs here (the migration API doesn't surface them), so we
            // resolve the target via its server-relative URL using the SP REST file endpoint.
            // Skip the whole pass when the bulk flags say no item has unique permissions — the
            // per-file GetSharePointIdsAsync resolution below is one Graph round-trip per file,
            // which on a 100k-file run is pure waste when 0 items need it. When some do, resolve
            // in parallel (bounded) instead of strictly sequentially.
            if (copyPermissions && permissionService != null && permissionFlags != null &&
                (permissionService.MatchSource || permissionFlags.Values.Any(v => v)))
            {
                var permCandidates = allTasks.Where(t =>
                    t.result.Status == CopyStatus.Success ||
                    // Files skipped as "Up to date" by Copy-if-newer still get their
                    // permissions refreshed — only permission changes may have occurred.
                    (t.result.Status == CopyStatus.Skipped && t.result.ErrorMessage == CopyResult.UpToDate)).ToList();

                await Parallel.ForEachAsync(permCandidates,
                    new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                    async (t, ct) =>
                {
                    var (job, result) = t;
                    try
                    {
                        var srcIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
                        if (!srcIds.HasValue)
                        {
                            MarkPermissionFailure(result, Loc.T("Svc_PermIdsNotResolved"));
                            return;
                        }
                        var flagKey = SharePointService.PermissionFlagKey(srcIds.Value.listId, srcIds.Value.listItemId);
                        if (!permissionFlags.TryGetValue(flagKey, out var hu)) return;
                        // A file this run created inherits already; one that was there before can have access of its own to take away.
                        if (!hu && !(permissionService.MatchSource && (overwriteMode != OverwriteMode.Skip || result.Status == CopyStatus.Skipped))) return;

                        var sub = job.TargetSubFolderPath?.Trim('/');
                        var tgtRelUrl = string.IsNullOrEmpty(sub)
                            ? $"{job.TargetLibraryServerRelativeUrl}/{job.SourceName}"
                            : $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{sub}/{job.SourceName}";

                        // *ByServerRelativePath(decodedurl=…): the *Url variant cannot resolve
                        // paths containing '#'/'%'/'+' even when percent-encoded (see
                        // ServerRelativePathArg), so those files silently lost their permissions.
                        // The path goes in the query string as an OData alias (decodedurl=@p): a deep file path inside the URL path is
                        // refused by SharePoint (maxUrlLength) — see SharePointService.ServerRelativePathArg.
                        var perm = await permissionService.CopyObjectPermissionsAsync(
                            job.SourceSiteUrl, job.TargetSiteUrl,
                            $"web/lists('{srcIds.Value.listId}')/items({srcIds.Value.listItemId})",
                            "web/GetFileByServerRelativePath(decodedurl=@p)/ListItemAllFields",
                            hasUniquePermissions: hu,
                            job.SourceName, ct,
                            targetAliasQuery: $"@p='{Uri.EscapeDataString(tgtRelUrl.Replace("'", "''"))}'");

                        if (perm.HasActivity)
                            AddPermissionRow(results, perm, result);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { MarkPermissionFailure(result, Loc.T("Svc_PermException", ex.Message)); }
                });
            }

            // Custom columns: same constraint and pattern as the permissions pass above — the
            // migration API doesn't surface Graph item IDs for imported files, so each target item
            // is resolved via its REST server-relative path (ApplyFileCustomFieldsByPathAsync)
            // instead of the Graph-based ApplyFileCustomFieldsAsync that Enhanced REST mode uses.
            if (copyCustomColumns && bulkFieldCache != null && columnMappings != null && bulkFieldCache.Count > 0)
            {
                // Files skipped as "Up to date" get their custom columns written again only while "re-apply on every run" is on (it is by
                // default): each costs a list-item lookup and a write, so on a 100,000-file re-run with nothing changed that is hundreds
                // of thousands of calls. Switched off, a re-run only touches what was actually copied (as Enhanced REST always does).
                var fieldCandidates = allTasks.Where(t =>
                    t.result.Status == CopyStatus.Success ||
                    (reapplyFolderMetadata && t.result.Status == CopyStatus.Skipped && t.result.ErrorMessage == CopyResult.UpToDate)).ToList();

                if (fieldCandidates.Count > 0)
                {
                    activityLog?.Report(Loc.T("Svc_ApplyingCustom", fieldCandidates.Count));
                    // Target listId is the same for every file in a given target library — resolve
                    // it once per distinct (site, library) pair rather than once per file.
                    var targetListIdCache = new System.Collections.Concurrent.ConcurrentDictionary<string, Task<string>>();

                    await Parallel.ForEachAsync(fieldCandidates,
                        new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                        async (t, ct) =>
                    {
                        var (job, result) = t;
                        try
                        {
                            var srcIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
                            if (!srcIds.HasValue) return;
                            var cacheKey = $"{srcIds.Value.listId}:{srcIds.Value.listItemId}";
                            if (!bulkFieldCache.TryGetValue(cacheKey, out var customFields) || customFields.Count == 0)
                                return;

                            var sub = job.TargetSubFolderPath?.Trim('/');
                            var tgtRelUrl = string.IsNullOrEmpty(sub)
                                ? $"{job.TargetLibraryServerRelativeUrl}/{job.SourceName}"
                                : $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{sub}/{job.SourceName}";

                            var listIdKey = $"{job.TargetSiteUrl}|{job.TargetLibraryServerRelativeUrl}";
                            var targetListId = await targetListIdCache.GetOrAdd(listIdKey,
                                _ => spService.GetListIdByServerRelativeUrlAsync(job.TargetSiteUrl, job.TargetLibraryServerRelativeUrl));

                            // ValidateUpdateListItem bumps Modified/Editor to the migrating account and
                            // now — the Migration API import already stamped the correct Modified/Editor
                            // via SPMI's <File> element, so this write must re-stamp them from the
                            // SOURCE file's own metadata. Folded into the SAME call as the custom-field
                            // write (via `restamp`) rather than a separate call afterward — one call
                            // instead of two, and one list-item-ID resolution instead of two.
                            //
                            // Prefer the bulk-read cache (same scan that fetched customFields, same
                            // cacheKey) over a live Graph call — falls back to GetFileMetadataAsync
                            // only on a cache miss (e.g. sourceMetaCache wasn't built, or this item
                            // was added to the source library after the bulk scan ran).
                            FileMetadata? srcMeta = null;
                            if (preserveMetadata)
                            {
                                srcMeta = sourceMetaCache != null && sourceMetaCache.TryGetValue(cacheKey, out var cachedMeta)
                                    ? cachedMeta
                                    : await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId);
                            }
                            var cfErr = await spService.ApplyFileCustomFieldsByPathAsync(
                                job.TargetSiteUrl, targetListId, tgtRelUrl, customFields, columnMappings, srcMeta, ct,
                                note => result.ErrorMessage ??= note,
                                clearBlanks: result.Status == CopyStatus.Skipped);   // a copied file is new; an up to date one was there before
                            result.CustomFieldStatus  = cfErr != null ? CopyStatus.Failed : CopyStatus.Success;
                            result.CustomFieldDetails = cfErr;
                            if (cfErr != null) result.ErrorMessage ??= cfErr;
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex)
                        {
                            result.CustomFieldStatus  = CopyStatus.Failed;
                            result.CustomFieldDetails = ex.Message;
                            result.ErrorMessage ??= Loc.T("Svc_CustomFieldsErr", ex.Message);
                        }
                    });
                }
            }
            // Files the package cannot get right on its own: a person with no email (System Account, SharePoint App...) comes out as the importing
            // account, and so does a Created By that differs from the first version's editor (the import takes the file's creator from its
            // first version). Stamp them afterwards, as folders are.
            // Only files whose metadata had such a person (recorded while the package was built), so an ordinary copy pays nothing for this.
            if (preserveMetadata)
            {
                var sysCandidates = allTasks.Where(t => t.result.Status == CopyStatus.Success && t.result.PostImportMetadata != null).ToList();
                if (sysCandidates.Count > 0)
                {
                    var listIds = new System.Collections.Concurrent.ConcurrentDictionary<string, Task<string>>();
                    await Parallel.ForEachAsync(sysCandidates,
                        new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                        async (t, ct) =>
                    {
                        var (job, result) = t;
                        try
                        {
                            var meta = result.PostImportMetadata!;
                            var sub = job.TargetSubFolderPath?.Trim('/');
                            var rel = string.IsNullOrEmpty(sub)
                                ? $"{job.TargetLibraryServerRelativeUrl}/{job.SourceName}"
                                : $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{sub}/{job.SourceName}";
                            var listId = await listIds.GetOrAdd($"{job.TargetSiteUrl}|{job.TargetLibraryServerRelativeUrl}",
                                _ => spService.GetListIdByServerRelativeUrlAsync(job.TargetSiteUrl, job.TargetLibraryServerRelativeUrl));
                            var err = await spService.StampSystemAccountOnItemByPathAsync(job.TargetSiteUrl, listId, rel, meta, force: true);
                            if (err != null) result.ErrorMessage ??= err;
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex) { result.ErrorMessage ??= ex.Message; }
                    });
                }
            }
            // A pending or rejected source file arrives as a draft (the import takes no approval status): put its status and the approver's
            // comment on the target file afterwards. Only files from a library that uses content approval are listed here.
            var moderationCandidates = allTasks.Where(t => t.result.Status == CopyStatus.Success && t.result.PostImportModerationStatus != null).ToList();
            if (moderationCandidates.Count > 0)
            {
                var modListIds = new System.Collections.Concurrent.ConcurrentDictionary<string, Task<string>>();
                await Parallel.ForEachAsync(moderationCandidates,
                    new ParallelOptions { MaxDegreeOfParallelism = 8, CancellationToken = cancellationToken },
                    async (t, ct) =>
                {
                    var (job, result) = t;
                    try
                    {
                        var sub = job.TargetSubFolderPath?.Trim('/');
                        var rel = string.IsNullOrEmpty(sub)
                            ? $"{job.TargetLibraryServerRelativeUrl}/{job.SourceName}"
                            : $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{sub}/{job.SourceName}";
                        var listId = await modListIds.GetOrAdd($"{job.TargetSiteUrl}|{job.TargetLibraryServerRelativeUrl}",
                            _ => spService.GetListIdByServerRelativeUrlAsync(job.TargetSiteUrl, job.TargetLibraryServerRelativeUrl));
                        if (await spService.IsModeratedAsync(job.TargetSiteUrl, listId))
                        {
                            var err = await spService.SetModerationByPathAsync(job.TargetSiteUrl, listId, rel, result.PostImportModerationStatus!.Value, result.PostImportModerationComments, ct);
                            if (err != null) result.ErrorMessage ??= err;
                        }
                        else spService.QueueModeration(job.TargetSiteUrl, listId, rel, result.PostImportModerationStatus!.Value, result.PostImportModerationComments);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { result.ErrorMessage ??= ex.Message; }
                });
            }
        }
        else
        {
            // Mode B: enhanced REST, parallel per-file. Parallel.ForEachAsync rather than
            // allTasks.Select(...) + Task.WhenAll: the Select form launches EVERY task immediately —
            // on a 250k-file run that's 250k async state machines plus a 250k-node SemaphoreSlim wait
            // queue plus a 250k-element array for WhenAll, well over 100 MB of pure scheduling
            // overhead before any file transfers, even though CopySingleFileAsync's own
            // AdaptiveParallelismController gate still limits how many run at once. ForEachAsync
            // only materializes MaxDegreeOfParallelism bodies at a time; the controller still governs
            // live (adaptive, shrink-on-throttle) width exactly as before — per-item exceptions are
            // already fully contained inside CopySingleFileAsync, so ForEachAsync's fail-fast
            // semantics don't change behavior.
            try
            {
                await Parallel.ForEachAsync(allTasks,
                    new ParallelOptions { MaxDegreeOfParallelism = maxParallel, CancellationToken = cancellationToken },
                    async (t, ct) => await CopySingleFileAsync(t.job, t.result, overwriteMode, copyVersions, maxVersions, controller, ct,
                        copyCustomColumns, columnMappings, bulkFieldCache, copyPages, remapPageWebPartUrls, preserveMetadata,
                        copyPermissions, permissionService, permissionFlags, permissionResults: results));
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                // Files that never started (still Pending) or were mid-copy never finished: Canceled, not left looking like work to do
                // (the report and the run journal skip Pending rows), the same as the Migration API path does.
                foreach (var (_, notDone) in allTasks.Where(t => t.result.Status is CopyStatus.Pending or CopyStatus.Copying))
                {
                    notDone.Status       = CopyStatus.Cancelled;
                    notDone.ErrorMessage = Loc.T("Svc_Cancelled");
                }
                await FlushPendingResultsAsync();
                throw;
            }
        }

        // One combined summary regardless of copy mode — both modes set CustomFieldStatus per row
        // above (Migration API via the post-import REST pass, Enhanced REST via CopySingleFileAsync).
        if (copyCustomColumns)
        {
            int customFieldFailures = allTasks.Count(t => t.result.CustomFieldStatus == CopyStatus.Failed);
            if (customFieldFailures > 0)
                activityLog?.Report(Loc.T("Svc_CustomFieldsPartial", customFieldFailures));
        }

        // SPMI already stamps folder timestamps via the manifest's TimeLastModified / TimeCreated /
        // Author / ModifiedBy attributes on <SPFolder> elements during import — no metadata
        // post-processing needed. Folder-level unique PERMISSIONS, however, are not representable
        // in the manifest, so with permissions enabled run the folder pass in permission-only mode
        // (applyMetadata: false) — previously folders with broken inheritance silently kept target
        // defaults in this mode.
        static IEnumerable<string> AncestorInclusivePaths(string path)
        {
            var parts = path.Split('/');
            return Enumerable.Range(1, parts.Length).Select(i => string.Join("/", parts.Take(i)));
        }
        // The target folders this run put something in, with every folder above them.
        HashSet<string> TouchedFolders(params CopyStatus[] statuses) => allTasks
            .Where(t => statuses.Contains(t.result.Status) && !string.IsNullOrEmpty(t.job.TargetSubFolderPath))
            .SelectMany(t => AncestorInclusivePaths(t.job.TargetSubFolderPath!))
            // Newly-created empty folders never appear in allTasks (see
            // newlyCreatedEmptyFolderPaths' declaration) — folded in here so they aren't filtered
            // out of the folder-metadata pass as "not touched this run".
            .Concat(newlyCreatedEmptyFolderPaths.Where(p => !string.IsNullOrEmpty(p)).SelectMany(AncestorInclusivePaths))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (isMigrationMode)
        {
            var spmiFolderJobs = jobs.Where(j => j.IsFolder).ToList();
            if (copyPermissions && permissionService != null && spmiFolderJobs.Count > 0)
                _ = ApplyAllFolderMetadataAsync(spmiFolderJobs, maxParallel, onMetadataDone, cancellationToken,
                    copyPermissions, permissionService, results, onFolderProgress,
                    // With a filter, only folders that hold something it let through: the pass creates the folders it visits.
                    dirtyFolderPaths: _filter != null ? TouchedFolders(CopyStatus.Success, CopyStatus.Skipped) : null, applyMetadata: false, activityLog: activityLog,
                    scannedFoldersByJob: scannedFoldersByJob);
            else
                onMetadataDone?.Report(true);
            return;
        }

        // For REST mode: only update folders that received at least one successful copy.
        // Build an ancestor-inclusive set from successful file job paths so we skip
        // every clean branch (e.g. unchanged folders when running "If Newer").
        var dirtyFolderPaths = TouchedFolders(CopyStatus.Success);

        var folderJobs = jobs.Where(j => j.IsFolder).ToList();
        bool anyFileCopied = results.Any(r => r.Status == CopyStatus.Success);
        // Permissions must not be gated on metadata options: with "Preserve metadata" off, or an
        // If-Newer re-run where every file was up to date but folder permissions changed at
        // source, folder permissions were silently skipped (files, by contrast, refresh their
        // permissions even when skipped as up to date). With permissions on, walk ALL folders
        // (dirty tracking only knows about file copies, not permission changes).
        bool wantsFolderPermissions = copyPermissions && permissionService != null;
        // reapplyFolderMetadata previously did nothing in this (Enhanced REST) branch — it was
        // consulted only on the Migration API path (see the call into migrationJobService above).
        // Its own tooltip promises "repairs folder dates/authors/color for every folder in the
        // selection on each run — needed to fix folder metadata on an already-copied target". With
        // it on, run the pass regardless of anyFileCopied and walk the WHOLE tree (dirtyFolderPaths
        // null), matching what SPMI already does; with it off, keep the existing
        // only-touch-what-changed behavior.
        bool wantsMetadataPass = preserveMetadata && (anyFileCopied || reapplyFolderMetadata);
        if (folderJobs.Count > 0 && (wantsMetadataPass || wantsFolderPermissions))
            _ = ApplyAllFolderMetadataAsync(folderJobs, maxParallel, onMetadataDone, cancellationToken,
                copyPermissions, permissionService, results, onFolderProgress,
                dirtyFolderPaths: _filter != null ? dirtyFolderPaths : (wantsFolderPermissions || reapplyFolderMetadata || dirtyFolderPaths.Count == 0) ? null : dirtyFolderPaths,
                applyMetadata: wantsMetadataPass, activityLog: activityLog,
                scannedFoldersByJob: scannedFoldersByJob);
        else
            onMetadataDone?.Report(true);
        } // end ExecuteCoreAsync
    }

    private async Task ApplyAllFolderMetadataAsync(
        IEnumerable<CopyJob> folderJobs, int maxParallel,
        IProgress<bool>? onDone, CancellationToken ct,
        bool copyPermissions = false,
        PermissionCopyService? permissionService = null,
        ObservableCollection<CopyResult>? permissionResults = null,
        IProgress<(int done, int total)>? folderProgress = null,
        HashSet<string>? dirtyFolderPaths = null,
        bool applyMetadata = true,
        IProgress<string>? activityLog = null,
        Dictionary<CopyJob, List<(string driveId, string itemId, string relativePath)>>? scannedFoldersByJob = null)
    {
        bool completed = true;
        // This pass was the one phase in the app with NO throttle protection at all: launched
        // fire-and-forget (`_ =`) after ExecuteCoreAsync already returned and its own Throttled
        // subscription was torn down, so its inner Parallel.ForEachAsync ran at raw maxParallel with
        // no adaptive gate — full width straight into a tenant the copy phase had just finished
        // depleting. Same soft-start + throttle-window-inheriting gate every other analysis phase
        // uses (see CreateThrottleAwareGate).
        using var gate = spService.CreateThrottleAwareGate(maxParallel, Math.Min(Math.Max(1, maxParallel), 2));
        void onThrottle(TimeSpan delay, int _, int __, string? ___) => gate.StepDown(delay);
        spService.Throttled += onThrottle;
        try
        {
            int[] done  = { 0 };
            int[] total = { 0 };
            foreach (var job in folderJobs)
            {
                List<(string driveId, string itemId, string relativePath)>? jobFolders = null;
                scannedFoldersByJob?.TryGetValue(job, out jobFolders);
                await ApplyFolderMetadataRecursiveAsync(job, maxParallel, gate, ct,
                    copyPermissions, permissionService, permissionResults,
                    done, total, folderProgress, dirtyFolderPaths, applyMetadata,
                    jobFolders, activityLog);
            }
        }
        catch (OperationCanceledException) { completed = false; }
        catch (Exception ex)
        {
            // Previously a bare `catch { }` left `completed = true` — an exception on folder #1 of
            // thousands (throttle retries exhausted, transient error) abandoned every remaining
            // folder in the sequential `foreach` above, yet the wizard reported "Folder metadata
            // updated" with no error visible anywhere, since this pass took no activityLog either.
            completed = false;
            activityLog?.Report(Loc.T("Svc_FolderMetaStopped", ex.Message));
        }
        finally { spService.Throttled -= onThrottle; }
        onDone?.Report(completed);
    }

    private async Task CopySingleFileAsync(
        CopyJob job,
        CopyResult result,
        OverwriteMode overwriteMode,
        bool copyVersions,
        int maxVersions,
        AdaptiveParallelismController controller,
        CancellationToken ct,
        bool copyCustomColumns = false,
        List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        bool copyPages = false,
        bool remapPageWebPartUrls = true,
        bool preserveMetadata = true,
        bool copyPermissions = false,
        PermissionCopyService? permissionService = null,
        Dictionary<string, bool>? permissionFlags = null,
        ObservableCollection<CopyResult>? permissionResults = null)
    {
        bool semaphoreAcquired = false;
        try { await controller.WaitAsync(ct); semaphoreAcquired = true; }
        catch (OperationCanceledException)
        {
            // Cancelled, not Skipped: this item never started (or didn't finish) — Skipped
            // otherwise means "compared and found already up to date." See CopyStatus.Cancelled.
            result.Status       = CopyStatus.Cancelled;
            result.ErrorMessage = Loc.T("Svc_Cancelled");
            return;
        }
        // Set once the file itself has copied/skipped successfully — used below to tell "cancelled
        // before the file ever landed" from "file landed fine, cancellation only interrupted the
        // best-effort permission refresh that follows". Without this distinction, a fully-copied
        // file whose permission step was cancelled got its Success/Skipped status silently
        // overwritten with Cancelled ("never actually attempted" per CopyResult's own status docs).
        bool copyCompleted = false;
        try
        {
            result.Status = CopyStatus.Copying;

            var targetParentId = await ResolveTargetParentAsync(job, ct);

            // Set when IfNewer finds the target already current: the file copy is skipped
            // but permissions (below) still refresh when enabled.
            string? upToDateItemId = null;
            var existedAtTarget = false;   // not looked up in Overwrite mode

            if (overwriteMode != OverwriteMode.Overwrite)
            {
                // One paginated listing per TARGET FOLDER (cached across every file in it — see
                // GetOrBuildFolderSnapshotAsync) instead of a GetFileInfoAsync Graph call per FILE.
                var folderSnapshot = await GetOrBuildFolderSnapshotAsync(job.TargetDriveId, targetParentId);
                if (folderSnapshot.TryGetValue(job.SourceName, out var existing))
                {
                    existedAtTarget = true;
                    if (overwriteMode == OverwriteMode.Skip)
                    {
                        result.Status = CopyStatus.Skipped;
                        return;
                    }
                    // IfNewer: copy only when the source changed since the target was written.
                    // job.SourceModified was already captured by the scan (SourceFileEntry.Modified,
                    // see the walk below) — fall back to a per-file Graph read only on the rare miss
                    // (an individually-selected file, which never goes through the walk, or a file
                    // whose metadata fetch failed during the scan).
                    var srcModified = job.SourceModified
                        ?? (await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)).ModifiedDateTime;
                    if (srcModified is { } sm && existing.Modified is { } tgtModified &&
                        TimestampComparer.IsUpToDate(sm, tgtModified))
                        upToDateItemId = existing.ItemId;
                }
            }

            string? targetGraphItemId;
            if (upToDateItemId != null)
            {
                targetGraphItemId   = upToDateItemId;
                result.Status       = CopyStatus.Skipped;
                result.ErrorMessage = CopyResult.UpToDate;
            }
            else
            {
                // Whether uploads should replace an existing target file. With Skip we returned
                // above if the file existed; with IfNewer we only reach here when replacing.
                bool overwrite = overwriteMode != OverwriteMode.Skip;

                if (copyVersions)
                {
                    // When overwriting with version history the old file goes first, so the copied versions replace the history rather than
                    // being appended to it. That happens only once the first version has been downloaded: deleting before the source was
                    // read lost the target file whenever the source could not be read.
                    var replayStarted = false;
                    SharePointService.RecycledFile? original = null;
                    async Task ClearTargetAsync()
                    {
                        if (overwrite) original = await spService.RecycleFileIfExistsAsync(job.TargetDriveId, targetParentId, job.SourceName, ct);
                        replayStarted = true;
                    }
                    try
                    {
                        targetGraphItemId = await CopyWithVersionsEnhancedRestAsync(job, result, targetParentId, ClearTargetAsync, maxVersions, ct,
                            copyCustomColumns, columnMappings, bulkFieldCache, preserveMetadata);
                    }
                    catch (Exception ex) when (replayStarted)   // before that nothing was written and the target is as it was
                    {
                        // The replay stopped part-way: the target now holds an older version as its current content, and a later
                        // Skip run would see the file and leave it that way for good. Whatever is there was created by this replay
                        // (an existing file was deleted above, or the Skip check proved there was none), so remove it.
                        var removed = true;
                        try { await spService.DeleteFileIfExistsAsync(job.TargetDriveId, targetParentId, job.SourceName); }
                        catch { removed = false; }
                        var restored = false;
                        if (original != null && removed)
                        {
                            try { restored = await spService.RestoreRecycledFileAsync(original); }
                            catch { restored = false; }
                        }
                        if (ex is OperationCanceledException && (original == null || restored)) throw;
                        throw new InvalidOperationException(
                            Loc.T(!removed ? "Svc_ReplayFailedTargetKept" : original == null ? "Svc_ReplayFailedTargetRemoved"
                                : restored ? "Svc_ReplayFailedOriginalRestored" : "Svc_ReplayFailedOriginalInBin", ex.Message), ex);
                    }
                }
                else
                    targetGraphItemId = await CopyCurrentVersionAsync(job, result, targetParentId, overwrite, ct,
                        copyCustomColumns, columnMappings, bulkFieldCache, copyPages, remapPageWebPartUrls, preserveMetadata,
                        replacesExisting: overwriteMode == OverwriteMode.Overwrite || existedAtTarget);

                result.Status = CopyStatus.Success;
            }
            copyCompleted = true;

            // Per-file permission copy (skipped if not enabled or file has inherited permissions)
            if (copyPermissions && permissionService != null && !string.IsNullOrEmpty(targetGraphItemId))
            {
                try
                {
                    var srcIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
                    if (!srcIds.HasValue)
                    {
                        MarkPermissionFailure(result, Loc.T("Svc_PermIdsNotResolved"));
                    }
                    else
                    {
                        var known = permissionFlags != null &
                            (permissionFlags ?? []).TryGetValue(
                                SharePointService.PermissionFlagKey(srcIds.Value.listId, srcIds.Value.listItemId),
                                out var hasUnique);
                        if (hasUnique || (known && permissionService.MatchSource && overwriteMode != OverwriteMode.Skip))
                        {
                            var tgtIds = await spService.GetSharePointIdsAsync(job.TargetDriveId, targetGraphItemId);
                            if (tgtIds.HasValue)
                            {
                                var perm = await permissionService.CopyObjectPermissionsAsync(
                                    job.SourceSiteUrl, job.TargetSiteUrl,
                                    $"web/lists('{srcIds.Value.listId}')/items({srcIds.Value.listItemId})",
                                    $"web/lists('{tgtIds.Value.listId}')/items({tgtIds.Value.listItemId})",
                                    hasUniquePermissions: hasUnique,
                                    job.SourceName, ct);
                                if ((perm.HasActivity) && permissionResults != null)
                                    AddPermissionRow(permissionResults, perm, result);
                            }
                            else MarkPermissionFailure(result, Loc.T("Svc_PermIdsNotResolved"));
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                // The file itself copied, so this stays non-fatal — but record it on the row instead of
                // reporting a clean Success for a file whose permissions were never applied.
                catch (Exception ex) { MarkPermissionFailure(result, Loc.T("Svc_PermException", ex.Message)); }
            }
        }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested && !copyCompleted)
        {
            // A timeout inside the request (a slow or throttled service), not a cancel by the user: a failed file that a re-run copies,
            // not a "Cancelled" row that looks like the user stopped it (and that nobody retries).
            result.Status       = CopyStatus.Failed;
            result.ErrorMessage = Loc.T("Svc_TimedOut");
        }
        catch (OperationCanceledException)
        {
            if (!copyCompleted)
            {
                // Cancelled, not Skipped: this item never started (or didn't finish) — Skipped
                // otherwise means "compared and found already up to date." See CopyStatus.Cancelled.
                result.Status       = CopyStatus.Cancelled;
                result.ErrorMessage = Loc.T("Svc_Cancelled");
            }
            // else: the file itself already copied/skipped successfully (result.Status is already
            // Success or Skipped) — cancellation only interrupted the best-effort permission
            // refresh afterward. Leave the real outcome in place rather than reporting a fully
            // present file as "never actually attempted".
        }
        catch (Microsoft.Graph.Models.ODataErrors.ODataError oe)
        {
            var detail = oe.Error?.Message ?? oe.Message;
            System.Diagnostics.Debug.WriteLine($"[CopySingle] ODataError HTTP {oe.ResponseStatusCode}: code={oe.Error?.Code}, message={detail}");
            result.Status       = CopyStatus.Failed;
            result.ErrorMessage = Loc.T("Svc_SpError", oe.ResponseStatusCode, detail);
        }
        catch (Exception ex)
        {
            result.Status       = CopyStatus.Failed;
            result.ErrorMessage = ex.Message;
        }
        finally
        {
            if (semaphoreAcquired) controller.Release();
        }
    }

    private async Task<string> ResolveTargetParentAsync(CopyJob job, CancellationToken ct)
    {
        if (string.IsNullOrEmpty(job.TargetParentItemId))
            throw new Exception(Loc.T("Svc_NoTargetParent"));

        if (string.IsNullOrEmpty(job.TargetSubFolderPath))
            return job.TargetParentItemId;

        return await spService.GetOrCreateFolderPathAsync(
            job.TargetDriveId, job.TargetParentItemId, job.TargetSubFolderPath);
    }

    private async Task<string?> CopyCurrentVersionAsync(
        CopyJob job, CopyResult result, string targetParentId, bool overwrite, CancellationToken ct,
        bool copyCustomColumns = false, List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        bool copyPages = false, bool remapPageWebPartUrls = true, bool preserveMetadata = true, bool replacesExisting = false)
    {
        ct.ThrowIfCancellationRequested();
        System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] START: {job.SourceName} isPage={job.IsPage}");

        // From the scan when the file came through the walk (same fields as the read), else one Graph call.
        var metadata = preserveMetadata
            ? job.SourceMetadata ?? await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)
            : new FileMetadata();
        System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] metadata fetched");

        string targetItemId;
        int    targetSitePagesId = 0;

        if (job.IsPage)
        {
            if (string.IsNullOrEmpty(job.TargetLibraryServerRelativeUrl))
                throw new Exception(Loc.T("Svc_NoTargetLibUrl"));
            var targetFolderRelUrl = string.IsNullOrEmpty(job.TargetSubFolderPath)
                ? job.TargetLibraryServerRelativeUrl
                : $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{job.TargetSubFolderPath}";

            // Pre-fetch source canvas BEFORE creating the stub.
            // Any file operation between CreatePageStub and SavePage (e.g. PatchFileSystemDate
            // via Graph) ends the SitePages editing session, causing SavePage to return 409.
            // By fetching first we can call SavePage the instant the stub exists.
            PageMetadata? pageMeta = null;
            string? metaErr = null;
            if (copyPages && !string.IsNullOrEmpty(job.SourceSiteUrl))
            {
                // By id: two folders of the library can each hold a page with this name.
                var srcIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId, ct);
                int? sourcePageId = srcIds.HasValue && int.TryParse(srcIds.Value.listItemId, out var srcNo) ? srcNo : null;
                var sourceLibRel = await spService.GetLibraryServerRelativeUrlAsync(job.SourceDriveId);
                (pageMeta, metaErr) = await spService.GetPageMetadataAsync(job.SourceSiteUrl, $"{sourceLibRel}/{job.SourceName}", sourcePageId);
                System.Diagnostics.Debug.WriteLine(
                    $"[CopyCurrentVersion] GetPageMetadata: {(pageMeta == null ? $"null — {metaErr}" : $"CanvasContent1={pageMeta.CanvasContent1?.Length ?? 0} chars")}");
            }
            // Stop before anything is touched: creating the stub first removed the existing target page and left an empty one in its place.
            if (copyPages && pageMeta == null)
                throw new Exception(Loc.T("Svc_PageReadFailed", metaErr ?? Loc.T("Svc_UnknownError")));

            // SharePoint only creates pages in the library root. One that belongs in a folder is built there under a temporary name and moved
            // into its folder once it is finished.
            var inFolder = !string.IsNullOrEmpty(job.TargetSubFolderPath);
            var stubName = inFolder ? $"SmartCopy-{Guid.NewGuid():N}.aspx" : job.SourceName;
            // A page in the library root is created under its own name, so the one it replaces has to go first.  It is put back when that fails.
            var replacedPage = overwrite && !inFolder ? await spService.RecycleFileIfExistsAsync(job.TargetDriveId, targetParentId, job.SourceName, ct) : null;
            try
            {
            (targetItemId, targetSitePagesId) = await spService.CreatePageStubAsync(
                job.TargetSiteUrl, inFolder ? job.TargetLibraryServerRelativeUrl : targetFolderRelUrl,
                job.TargetDriveId, inFolder ? "root" : targetParentId, stubName, titleFrom: job.SourceName);
            System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] stub created: graphItemId={targetItemId} sitePagesId={targetSitePagesId}");

            // SavePage + Publish immediately (do not allow any other file operation in between)
            if (pageMeta != null)
            {
                var effectiveSrc = remapPageWebPartUrls ? job.SourceSiteUrl : job.TargetSiteUrl;
                var saveErr = await spService.SavePageContentAsync(
                    job.TargetSiteUrl, targetSitePagesId, pageMeta, effectiveSrc);
                if (saveErr != null)
                {
                    // Fail loudly: a stub whose content never saved is a blank page, and marking
                    // it Success hid exactly that. Re-running with overwrite recreates it.
                    System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] SavePage FAILED: {saveErr}");
                    throw new Exception(Loc.T("Svc_PageSaveFailed", saveErr));
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] SavePage OK");
                }

                var pubErr = await spService.PublishPageAsync(job.TargetSiteUrl, targetSitePagesId);
                if (pubErr != null)
                {
                    System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] Publish warning: {pubErr}");
                    result.ErrorMessage ??= $"Page copied but left as a draft: {pubErr}";
                }
                else
                    System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] page published OK");
            }
            else
            {
                // copyPages is deliberately off — pageMeta was never fetched, so this stub is an
                // intentionally shallow copy, not a failure.
                result.ErrorMessage = Loc.T("Svc_PageNoContent");
            }
            if (inFolder)
            {
                if (string.IsNullOrEmpty(targetItemId)) throw new Exception(Loc.T("Svc_PageMoveFailed", job.TargetSubFolderPath, Loc.T("Svc_UnknownError")));
                try { await spService.MovePageIntoFolderAsync(job.TargetDriveId, targetItemId, targetParentId, job.SourceName, overwrite, ct); }
                catch (Exception ex) when (ex is not OperationCanceledException)
                { throw new Exception(Loc.T("Svc_PageMoveFailed", job.TargetSubFolderPath, ex.Message), ex); }
            }
            }
            catch when (inFolder)
            {
                // Never leave the temporary page behind in the library root.
                try { await spService.PermanentlyDeleteFileAsync(job.TargetSiteUrl, $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{stubName}", ct: CancellationToken.None); }
                catch { /* the failure below is what the user needs to see */ }
                throw;
            }
            catch (Exception ex) when (replacedPage != null)
            {
                var restored = false;
                try
                {
                    await spService.PermanentlyDeleteFileAsync(job.TargetSiteUrl, $"{job.TargetLibraryServerRelativeUrl.TrimEnd('/')}/{stubName}", ct: CancellationToken.None);
                    restored = await spService.RestoreRecycledFileAsync(replacedPage);
                }
                catch (Exception) { /* it stays in the recycle bin, and the row says so */ }
                if (ex is OperationCanceledException && restored) throw;
                throw new Exception(Loc.T(restored ? "Svc_ReplaceFailedRestored" : "Svc_ReplaceFailedInBin", ex is OperationCanceledException ? Loc.T("Svc_Cancelled") : ex.Message), ex);
            }
        }
        else
        {
            System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] downloading…");
            // Take the large-file slot BEFORE opening the download: opening it first left every file
            // queued on the 2-slot gate holding an idle, unread connection that the server can drop
            // before the file's turn comes (a failed copy with no retry on this path).
            bool isLargeFile = IsLargeForBuffering(job.SourceSize);
            if (isLargeFile) await _largeFileGate.WaitAsync(ct);
            try
            {
                using var ms = CreateTransferBuffer(isLargeFile, job.SourceSize);
                await spService.DownloadToStreamAsync(job.SourceDriveId, job.SourceItemId, null, ms, ct);
                System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] downloaded {ms.Length} bytes, uploading…");
                // "Fix links": an Office file's links to copied content are pointed at the copy (a new buffer, the original is left alone).
                var (linkFixed, linksFixed) = !isLargeFile && LinkFixing.IsCandidateFile(job.SourceName)
                    ? await LinkFixing.FixOfficeAsync(ms, job.SourceName, job.TargetDisplayPath, job.VerifyKey, ct) : (null, 0);
                await using var linkFixedOwner = linkFixed;
                if (linksFixed > 0) result.ErrorMessage ??= Loc.T("Link_RowNote", linksFixed);
                targetItemId = await spService.UploadFileAsync(job.TargetDriveId, targetParentId, job.SourceName, linkFixed ?? ms, overwrite, ct: ct);
                System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] upload complete, targetItemId={targetItemId}");
            }
            finally { if (isLargeFile) _largeFileGate.Release(); }
        }

        result.VersionsCopied = 1;
        result.VersionsTotal  = 1;
        if (!string.IsNullOrEmpty(targetItemId))
        {
            // For pages these run AFTER Publish so the editing session is already closed —
            // no 409 conflicts from Graph PATCH competing with the SitePages session.

            // Custom columns FIRST: ValidateUpdateListItem bumps Modified/Editor, so the
            // metadata stamp below must come last for preserved dates to survive.
            if (copyCustomColumns && bulkFieldCache != null && columnMappings != null)
            {
                System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] applying custom columns…");
                var spIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
                if (spIds.HasValue && bulkFieldCache.TryGetValue($"{spIds.Value.listId}:{spIds.Value.listItemId}", out var customFields))
                {
                    var cfErr = await spService.ApplyFileCustomFieldsAsync(
                        job.TargetDriveId, targetItemId, customFields, columnMappings, ct, clearBlanks: replacesExisting);
                    result.CustomFieldStatus  = cfErr != null ? CopyStatus.Failed : CopyStatus.Success;
                    result.CustomFieldDetails = cfErr;
                    if (cfErr != null) result.ErrorMessage ??= cfErr;
                }
            }

            if (preserveMetadata)
            {
                // PatchFileSystemDate FIRST: it creates a phantom version attributed to the
                // migrating user (see the version-replay path's design note), so the Editor/dates
                // stamp must come after it — the old Apply→Patch order left the newest version
                // attributed to the copying account.
                if (metadata.ModifiedDateTime.HasValue)
                {
                    var fsErr = await spService.PatchFileSystemDateAsync(
                        job.TargetDriveId, targetItemId,
                        metadata.ModifiedDateTime.Value, metadata.CreatedDateTime);
                    if (fsErr != null)
                    {
                        System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] PatchFileSystemDate warning: {fsErr}");
                        result.ErrorMessage ??= fsErr;
                    }
                }
                System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] applying file metadata…");
                var err = await spService.ApplyFileMetadataAsync(job.TargetDriveId, targetItemId, job.TargetSiteId, metadata);
                if (err != null)
                {
                    System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] ApplyFileMetadata warning: {err}");
                    result.ErrorMessage ??= err;
                }
                // a person with no email (System Account, SharePoint App...) would otherwise stay the running account
                if (!job.IsPage)
                {
                    var systemErr = await spService.StampSystemAccountOnItemAsync(job.TargetDriveId, targetItemId, metadata);
                    if (systemErr != null) result.ErrorMessage ??= systemErr;
                }
            }
        }
        // The date/author/column writes above each save the page again as a new minor (draft) version, which left a
        // copied page showing 1.1 instead of published. Publish once more so the copy ends as a published page.
        if (job.IsPage && targetSitePagesId != 0 && copyPages && !string.IsNullOrEmpty(targetItemId))
        {
            var rePubErr = await spService.PublishPageAsync(job.TargetSiteUrl, targetSitePagesId);
            if (rePubErr != null)
                result.ErrorMessage ??= $"Page copied but left as a draft: {rePubErr}";
        }
        // A library with minor versions saves the upload as a draft; a published source file must end published.
        if (!job.IsPage && !string.IsNullOrEmpty(targetItemId))
        {
            var pubNote = await spService.PublishTargetIfSourcePublishedAsync(job.SourceDriveId, job.SourceItemId, job.TargetDriveId, targetItemId, ct);
            if (pubNote != null) result.ErrorMessage ??= pubNote;
        }
        System.Diagnostics.Debug.WriteLine($"[CopyCurrentVersion] DONE: {job.SourceName}");
        return targetItemId;
    }

    // Mode B: enhanced REST version copy.
    // For each version (oldest-first):
    //   Upload → record upload-version ID U
    //   PatchFileSystemDate → creates phantom P with correct date
    //   ValidateUpdateListItem on P → sets per-version Editor/Author (NEW vs v1)
    //   DeleteItemVersion(U) → removes upload-time version
    // Result: versions 2,4,6,… (2× count) with correct dates AND correct per-version editors.
    private async Task<string?> CopyWithVersionsEnhancedRestAsync(
        CopyJob job, CopyResult result, string targetParentId, Func<Task> clearTarget, int maxVersions,
        CancellationToken ct,
        bool copyCustomColumns = false, List<ColumnMapping>? columnMappings = null,
        Dictionary<string, Dictionary<string, object?>>? bulkFieldCache = null,
        bool preserveMetadata = true)
    {
        var metadata    = job.SourceMetadata ?? await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId);
        var allVersions = await spService.GetVersionsAsync(job.SourceDriveId, job.SourceItemId);
        var versions    = maxVersions > 0 && allVersions.Count > maxVersions
            ? allVersions.TakeLast(maxVersions).ToList()
            : allVersions;
        await spService.EnrichVersionEditorsAsync(job.SourceDriveId, job.SourceItemId, versions, ct);
        result.VersionsTotal      = versions.Count;
        result.VersionsBytesTotal = versions.Sum(v => v.Size ?? metadata.Size ?? job.SourceSize ?? 0);

        string targetItemId = string.Empty;

        foreach (var version in versions)
        {
            ct.ThrowIfCancellationRequested();
            if (version.Id == null) continue;

            bool isLast = version == versions[^1];

            // version.Size (this specific version's byte count) is the accurate figure; fall back to
            // the file's current size if a version didn't report one, same fallback order
            // MigrationJobService uses for the same decision.
            // The gate is taken BEFORE the download is opened (see CopyCurrentVersion above).
            bool isLargeFile = IsLargeForBuffering(version.Size ?? job.SourceSize);
            if (isLargeFile) await _largeFileGate.WaitAsync(ct);
            try
            {
                using var ms = CreateTransferBuffer(isLargeFile, version.Size ?? job.SourceSize);
                await spService.DownloadToStreamAsync(job.SourceDriveId, job.SourceItemId, isLast ? null : version.Id, ms, ct);

                // Always overwrite during version replay: after version 1 uploads, the file exists,
                // so the final (current) version's upload must replace it too — with overwrite=false
                // (Skip mode) the ≥4MB upload-session path 409'd and left an OLD version as the
                // target's current content. Skip semantics are enforced by the existence check in
                // CopySingleFileAsync before replay ever starts.
                // "Fix links": only the current version is rewritten; older versions keep the links they had.
                var (linkFixedVersion, versionLinksFixed) = isLast && !isLargeFile && LinkFixing.IsCandidateFile(job.SourceName)
                    ? await LinkFixing.FixOfficeAsync(ms, job.SourceName, job.TargetDisplayPath, job.VerifyKey, ct) : (null, 0);
                await using var linkFixedVersionOwner = linkFixedVersion;
                if (versionLinksFixed > 0) result.ErrorMessage ??= Loc.T("Link_RowNote", versionLinksFixed);
                if (targetItemId.Length == 0) await clearTarget();
                targetItemId = await spService.UploadFileAsync(
                    job.TargetDriveId, targetParentId, job.SourceName, linkFixedVersion ?? ms, overwrite: true, ct: ct);
            }
            finally { if (isLargeFile) _largeFileGate.Release(); }

            if (preserveMetadata)
            {
                // Record the upload version before PatchFileSystemDate creates the phantom
                var uploadVersionId = await spService.GetCurrentVersionIdAsync(job.TargetDriveId, targetItemId);

                // PatchFileSystemDate: sets date visible in version history, creates phantom P
                var versionDate = version.LastModifiedDateTime ?? DateTimeOffset.UtcNow;
                var fsErr = await spService.PatchFileSystemDateAsync(
                    job.TargetDriveId, targetItemId, versionDate,
                    isLast ? metadata.CreatedDateTime : null);
                if (fsErr != null) result.ErrorMessage ??= fsErr;

                // ValidateUpdateListItem on phantom P: set per-version editor
                var versionEditorEmail = SharePointService.GetIdentityEmail(version.LastModifiedBy?.User)
                                         ?? metadata.ModifiedByEmail;
                var perVersionMeta = new FileMetadata
                {
                    CreatedDateTime  = isLast ? metadata.CreatedDateTime : null,
                    CreatedByEmail   = isLast ? metadata.CreatedByEmail : null,
                    ModifiedDateTime = versionDate,
                    // The current version takes the item's own Modified By (what the file list shows): the version record's editor
                    // can differ from it (content an earlier migration tool moved, or an item stamped after its last save).
                    ModifiedByEmail  = isLast ? metadata.ModifiedByEmail ?? versionEditorEmail : versionEditorEmail,
                };
                var metaErr = await spService.ApplyFileMetadataAsync(
                    job.TargetDriveId, targetItemId, job.TargetSiteId, perVersionMeta);
                if (metaErr != null) result.ErrorMessage ??= metaErr;

                // Delete the upload version U; keep phantom P with correct date + editor
                if (uploadVersionId != null)
                {
                    var delErr = await spService.DeleteItemVersionAsync(
                        job.TargetDriveId, targetItemId, uploadVersionId);
                    if (delErr != null) result.ErrorMessage ??= delErr;
                }
                else
                {
                    // GetCurrentVersionIdAsync failed (transient Graph error) — previously silent,
                    // since the `if` above simply skipped the delete with no error recorded. The
                    // upload-time version now stays behind as a permanent duplicate entry in the
                    // target's version history alongside the correctly-dated phantom.
                    result.ErrorMessage ??= Loc.T("Svc_TempVersionNotFound");
                }
            }

            result.VersionsCopied++;
        }
        // Nothing usable came back for the source's history: nothing was written, so this is a failure, not an empty success.
        if (targetItemId.Length == 0) throw new InvalidOperationException(Loc.T("Svc_NoVersionsRead"));

        // Apply custom column values once (on the final version target item)
        if (copyCustomColumns && bulkFieldCache != null && columnMappings != null &&
            !string.IsNullOrEmpty(targetItemId))
        {
            var spIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
            if (spIds.HasValue && bulkFieldCache.TryGetValue($"{spIds.Value.listId}:{spIds.Value.listItemId}", out var customFields) &&
                customFields.Count > 0)
            {
                var cfErr = await spService.ApplyFileCustomFieldsAsync(
                    job.TargetDriveId, targetItemId, customFields, columnMappings);
                result.CustomFieldStatus  = cfErr != null ? CopyStatus.Failed : CopyStatus.Success;
                result.CustomFieldDetails = cfErr;
                if (cfErr != null) result.ErrorMessage ??= cfErr;

                // ValidateUpdateListItem bumps Modified/Editor — re-stamp the final
                // version's metadata so the preserved dates survive the field write.
                if (preserveMetadata && versions.Count > 0)
                {
                    var lastVersion = versions[^1];
                    var finalMeta = new FileMetadata
                    {
                        CreatedDateTime  = metadata.CreatedDateTime,
                        CreatedByEmail   = metadata.CreatedByEmail,
                        ModifiedDateTime = lastVersion.LastModifiedDateTime ?? metadata.ModifiedDateTime,
                        // The item's own Modified By wins over the last version record's editor (they can differ for content an earlier
                        // migration tool moved); this re-stamp runs last, so taking the version editor here undid the right value.
                        ModifiedByEmail  = metadata.ModifiedByEmail
                                           ?? SharePointService.GetIdentityEmail(lastVersion.LastModifiedBy?.User),
                    };
                    var restampErr = await spService.ApplyFileMetadataAsync(
                        job.TargetDriveId, targetItemId, job.TargetSiteId, finalMeta);
                    if (restampErr != null) result.ErrorMessage ??= restampErr;
                }
            }
        }
        // The item's own people, last: a person with no email is stamped as the System Account (the writes above leave them out)
        if (preserveMetadata && versions.Count > 0 && !string.IsNullOrEmpty(targetItemId) && !job.IsPage)
        {
            var systemErr = await spService.StampSystemAccountOnItemAsync(job.TargetDriveId, targetItemId, new FileMetadata
            {
                CreatedDateTime  = metadata.CreatedDateTime,
                CreatedByEmail   = metadata.CreatedByEmail,
                ModifiedDateTime = versions[^1].LastModifiedDateTime ?? metadata.ModifiedDateTime,
                ModifiedByEmail  = metadata.ModifiedByEmail,
            });
            if (systemErr != null) result.ErrorMessage ??= systemErr;
        }
        if (!job.IsPage && !string.IsNullOrEmpty(targetItemId))
        {
            var pubNote = await spService.PublishTargetIfSourcePublishedAsync(job.SourceDriveId, job.SourceItemId, job.TargetDriveId, targetItemId, ct);
            if (pubNote != null) result.ErrorMessage ??= pubNote;
        }
        return targetItemId;
    }

    private async Task ApplyFolderMetadataRecursiveAsync(
        CopyJob job, int maxParallel, AdaptiveParallelismController gate, CancellationToken ct,
        bool copyPermissions = false,
        PermissionCopyService? permissionService = null,
        ObservableCollection<CopyResult>? permissionResults = null,
        int[]? folderDone = null, int[]? folderTotal = null,
        IProgress<(int done, int total)>? folderProgress = null,
        HashSet<string>? dirtyFolderPaths = null,
        bool applyMetadata = true,
        List<(string driveId, string itemId, string relativePath)>? scannedFolders = null,
        IProgress<string>? activityLog = null)
    {
        var prefix = string.IsNullOrEmpty(job.TargetSubFolderPath) ? "" : job.TargetSubFolderPath + "/";

        // Folders have no result row of their own, so a failed metadata write or permission copy used
        // to vanish: the error strings were discarded and the exceptions swallowed, while the wizard
        // reported "Folder metadata updated". Surface them in the activity log instead — the first few
        // individually, then a count — so a library-wide problem is visible without flooding the feed.
        int folderIssueCount = 0;
        void ReportFolderIssue(string path, string what, string? detail)
        {
            if (detail == null) return;
            int n = Interlocked.Increment(ref folderIssueCount);
            FolderIssueReported?.Invoke(Loc.T("Svc_FolderIssue", path, what, detail));
            if (n <= 5) activityLog?.Report(Loc.T("Svc_FolderIssue", path, what, detail));
            else if (n == 6) activityLog?.Report(Loc.T("Svc_FolderIssueMore"));
        }
        void ReportFolderPermission(string path, PermissionCopyResult perm)
        {
            if (perm.Error != null) ReportFolderIssue(path, Loc.T("Svc_FolderIssuePermissions"), perm.Error);
            else if (perm.LeftOutText() is { Length: > 0 } left)
                ReportFolderIssue(path, Loc.T("Svc_FolderIssuePermissions"), left.TrimStart(';', ' '));
        }

        // Folder color is written via the path-based foldercoloring endpoint, so this pass needs the
        // target library's server-relative URL to build each folder's path. Resolved once per job
        // (one Graph call) and only when metadata is actually being applied; a failure here just
        // disables color for this job rather than failing the pass.
        string? targetLibRelUrl = null;
        if (applyMetadata)
        {
            try { targetLibRelUrl = await spService.GetLibraryServerRelativeUrlAsync(job.TargetDriveId); }
            catch { /* color skipped for this job */ }
        }

        // Applies folder color, ordered BEFORE the date/author correction: the coloring endpoint
        // writes the folder's list item, so it stamps Editor/Modified — doing it first means
        // ApplyFileMetadataAsync overwrites those side effects. Non-fatal by design.
        async Task StampColorIfAnyAsync(FileMetadata meta, string targetRelativePath)
        {
            if (string.IsNullOrEmpty(meta.ColorHex) || targetLibRelUrl == null) return;
            try
            {
                await spService.StampFolderColorAsync(
                    job.TargetSiteUrl, $"{targetLibRelUrl}/{targetRelativePath}", meta.ColorHex!, ct);
            }
            catch (OperationCanceledException) { throw; }
            catch { /* color is cosmetic — never fail a folder over it */ }
        }

        // With dirty tracking, only update the root folder if a file was copied into it or a descendant.
        bool hasRoot = !job.IsLibrary && job.SourceItemId != "root"
                    && (dirtyFolderPaths == null || dirtyFolderPaths.Contains(FixDir(prefix + job.SourceName)));
        if (hasRoot)
        {
            if (folderTotal != null) Interlocked.Increment(ref folderTotal[0]);
            folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));

            var rootTargetId = await spService.GetOrCreateFolderPathAsync(
                job.TargetDriveId, job.TargetParentItemId, FixDir(prefix + job.SourceName));
            if (applyMetadata)
            {
                // Folder, not a file — opt into the folder-color read (see GetFileMetadataAsync).
                var rootMeta = await spService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId, includeFolderColor: true);
                var rootPath = FixDir(prefix + job.SourceName);
                await StampColorIfAnyAsync(rootMeta, rootPath);
                if (!string.IsNullOrEmpty(rootMeta.ContentTypeName))
                {
                    var rootTgtIds = await spService.GetSharePointIdsAsync(job.TargetDriveId, rootTargetId);
                    if (rootTgtIds.HasValue && int.TryParse(rootTgtIds.Value.listItemId, out var rootItemNo))
                        ReportFolderIssue(rootPath, Loc.T("Svc_FolderIssueContentType"),
                            await spService.SetFolderContentTypeByItemAsync(rootTgtIds.Value.siteUrl, rootTgtIds.Value.listId, rootItemNo, rootMeta.ContentTypeName, ct));
                }
                // Same ordering rule as the file path (see CopyCurrentVersionAsync): the Graph
                // fileSystemInfo PATCH re-stamps the item as the migrating account, so it runs FIRST and
                // the author/editor/date stamp runs last — the old Apply→Patch order left every folder's
                // Modified By set to the copying account.
                if (rootMeta.ModifiedDateTime.HasValue)
                    ReportFolderIssue(rootPath, Loc.T("Svc_FolderIssueDates"),
                        await spService.PatchFileSystemDateAsync(job.TargetDriveId, rootTargetId,
                            rootMeta.ModifiedDateTime.Value, rootMeta.CreatedDateTime));
                ReportFolderIssue(rootPath, Loc.T("Svc_FolderIssueMetadata"),
                    await spService.ApplyFileMetadataAsync(job.TargetDriveId, rootTargetId, job.TargetSiteId, rootMeta));
                ReportFolderIssue(rootPath, Loc.T("Svc_FolderIssueMetadata"),
                    await spService.StampSystemAccountOnItemAsync(job.TargetDriveId, rootTargetId, rootMeta, unresolvedAsSystemAccount: true));
            }

            if (copyPermissions && permissionService != null && permissionResults != null)
            {
                try
                {
                    var srcIds = await spService.GetSharePointIdsAsync(job.SourceDriveId, job.SourceItemId);
                    var tgtIds = await spService.GetSharePointIdsAsync(job.TargetDriveId, rootTargetId);
                    if (srcIds.HasValue && tgtIds.HasValue)
                    {
                        var srcApiPath = $"web/lists('{srcIds.Value.listId}')/items({srcIds.Value.listItemId})";
                        var hasUnique  = await spService.TryGetHasUniqueRoleAssignmentsAsync(job.SourceSiteUrl, srcApiPath, ct);
                        var perm = await permissionService.CopyObjectPermissionsAsync(
                            job.SourceSiteUrl, job.TargetSiteUrl,
                            srcApiPath,
                            $"web/lists('{tgtIds.Value.listId}')/items({tgtIds.Value.listItemId})",
                            hasUniquePermissions: hasUnique,
                            job.SourceName, ct);
                        if (perm.HasActivity)
                        {
                            AddPermissionRow(permissionResults, perm, null); // folder result — no matching file row
                            ReportFolderPermission(prefix + job.SourceName, perm);
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { ReportFolderIssue(prefix + job.SourceName, Loc.T("Svc_FolderIssuePermissions"), ex.Message); }
            }

            if (folderDone != null) Interlocked.Increment(ref folderDone[0]);
            folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));
        }

        // Sourced from the main scan (see SourceFileEntry.IsFolder / scannedFoldersByJob), not a
        // separate EnumerateFoldersAsync re-walk of the whole tree — that re-walk was redundant (the
        // scan already visited every folder), serial, and had no throttle protection at all. Falls
        // back to the old re-walk only if the scan didn't capture anything for this job (e.g. a
        // caller that bypassed the normal scan path), so a genuinely empty/unexpected gap doesn't
        // silently skip every subfolder's metadata.
        List<(string driveId, string itemId, string relativePath)> subFolders;
        if (scannedFolders != null)
        {
            subFolders = scannedFolders;
        }
        else
        {
            subFolders = [];
            await foreach (var item in spService.EnumerateFoldersAsync(job.SourceDriveId, job.SourceItemId, ct: ct))
                subFolders.Add(item);
        }

        // With dirty tracking, skip subfolders that received no successful copies.
        // EnumerateFoldersAsync returns all descendants, so we filter the flat list here.
        if (dirtyFolderPaths != null)
            subFolders = subFolders
                .Where(sf =>
                {
                    var tp = FixDir(job.IsLibrary ? prefix + sf.relativePath
                                                  : prefix + $"{job.SourceName}/{sf.relativePath}");
                    return dirtyFolderPaths.Contains(tp);
                })
                .ToList();

        if (folderTotal != null) Interlocked.Add(ref folderTotal[0], subFolders.Count);
        folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));

        await Parallel.ForEachAsync(subFolders,
            new ParallelOptions { MaxDegreeOfParallelism = maxParallel, CancellationToken = ct },
            async (item, innerCt) =>
            {
                // The gate (not MaxDegreeOfParallelism) governs live concurrency: it soft-starts and
                // shrinks on throttle, so effective width = min(maxParallel, gate limit) — see
                // ApplyAllFolderMetadataAsync, which owns the gate and its Throttled subscription.
                await gate.WaitAsync(innerCt);
                try
                {
                var (driveId, itemId, relativePath) = item;
                var targetPath = FixDir(job.IsLibrary ? prefix + relativePath : prefix + $"{job.SourceName}/{relativePath}");
                // A folder the pre-copy check refused (a name or path SharePoint will not take) was already told to the user; creating it
                // here would only fail again, and used to stop this pass.
                if (!string.IsNullOrEmpty(job.TargetLibraryServerRelativeUrl) &&
                    FindDestinationNameProblem(job.TargetLibraryServerRelativeUrl, targetPath) != null)
                {
                    if (folderDone != null) Interlocked.Increment(ref folderDone[0]);
                    folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));
                    return;
                }
                string targetFolderId;
                try
                {
                    targetFolderId = await spService.GetOrCreateFolderPathAsync(
                        job.TargetDriveId, job.TargetParentItemId, targetPath);
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    // One folder that cannot be created is reported; the others still get their dates and people.
                    ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueMetadata"), ex.Message);
                    if (folderDone != null) Interlocked.Increment(ref folderDone[0]);
                    folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));
                    return;
                }
                if (applyMetadata)
                {
                  try
                  {
                    // Folder, not a file — opt into the folder-color read (see GetFileMetadataAsync).
                    var meta = await spService.GetFileMetadataAsync(driveId, itemId, includeFolderColor: true);
                    await StampColorIfAnyAsync(meta, targetPath);
                    // A folder on a custom content type (a Document Set, say) goes onto it first: that write bumps Modified,
                    // and the date and author stamps below put the source values back.
                    if (!string.IsNullOrEmpty(meta.ContentTypeName))
                    {
                        var tgtIds = await spService.GetSharePointIdsAsync(job.TargetDriveId, targetFolderId);
                        if (tgtIds.HasValue && int.TryParse(tgtIds.Value.listItemId, out var tgtItemNo))
                            ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueContentType"),
                                await spService.SetFolderContentTypeByItemAsync(tgtIds.Value.siteUrl, tgtIds.Value.listId, tgtItemNo, meta.ContentTypeName, innerCt));
                    }
                    // PATCH first, author/editor/date stamp last — see the root-folder note above.
                    if (meta.ModifiedDateTime.HasValue)
                        ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueDates"),
                            await spService.PatchFileSystemDateAsync(job.TargetDriveId, targetFolderId,
                                meta.ModifiedDateTime.Value, meta.CreatedDateTime));
                    ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueMetadata"),
                        await spService.ApplyFileMetadataAsync(job.TargetDriveId, targetFolderId, job.TargetSiteId, meta));
                    ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueMetadata"),
                        await spService.StampSystemAccountOnItemAsync(job.TargetDriveId, targetFolderId, meta, unresolvedAsSystemAccount: true));
                  }
                  catch (OperationCanceledException) { throw; }
                  catch (Exception ex) { ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssueMetadata"), ex.Message); }
                }

                if (copyPermissions && permissionService != null && permissionResults != null)
                {
                    try
                    {
                        var srcIds = await spService.GetSharePointIdsAsync(driveId, itemId);
                        var tgtIds = await spService.GetSharePointIdsAsync(job.TargetDriveId, targetFolderId);
                        if (srcIds.HasValue && tgtIds.HasValue)
                        {
                            var srcApiPath = $"web/lists('{srcIds.Value.listId}')/items({srcIds.Value.listItemId})";
                            var hasUnique  = await spService.TryGetHasUniqueRoleAssignmentsAsync(job.SourceSiteUrl, srcApiPath, innerCt);
                            var perm = await permissionService.CopyObjectPermissionsAsync(
                                job.SourceSiteUrl, job.TargetSiteUrl,
                                srcApiPath,
                                $"web/lists('{tgtIds.Value.listId}')/items({tgtIds.Value.listItemId})",
                                hasUniquePermissions: hasUnique,
                                System.IO.Path.GetFileName(relativePath), innerCt);
                            if (perm.HasActivity)
                            {
                                AddPermissionRow(permissionResults, perm, null); // folder result — no matching file row
                                ReportFolderPermission(targetPath, perm);
                            }
                        }
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { ReportFolderIssue(targetPath, Loc.T("Svc_FolderIssuePermissions"), ex.Message); }
                }

                if (folderDone != null) Interlocked.Increment(ref folderDone[0]);
                folderProgress?.Report((folderDone?[0] ?? 0, folderTotal?[0] ?? 0));
                }
                finally { gate.Release(); }
            });
    }

    // SharePoint Online limits: 400 characters for the whole decoded server-relative path, 255 per segment.
    internal const int MaxServerRelativePathLength = 400;
    internal const int MaxNameSegmentLength        = 255;

    // Pre-copy check: returns a localized reason when the destination path for an item (library-relative,
    // folders plus leaf name, '/'-separated) could not be created by SharePoint, or null when it is fine.
    // Runs against the DESTINATION path — the source path already fits, but the destination base path is
    // often longer. libraryServerRelativeUrl may be empty, in which case only the name checks run.
    public static string? FindDestinationNameProblem(string libraryServerRelativeUrl, string relativeTargetPath)
    {
        var segments = relativeTargetPath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        foreach (var seg in segments)
        {
            // char.IsWhiteSpace also covers non-breaking and other Unicode spaces, which are invisible in listings.
            if (char.IsWhiteSpace(seg[0]) || char.IsWhiteSpace(seg[^1]))
                return Loc.T("Pre_NameWhitespace", VisibleSpaces(seg));
            if (seg[^1] == '.')
                return Loc.T("Pre_NameTrailingDot", seg);
            if (seg.Length > MaxNameSegmentLength)
                return Loc.T("Pre_NameTooLong", seg.Length > 60 ? seg[..60] + "…" : seg, seg.Length, MaxNameSegmentLength);
        }

        if (!string.IsNullOrEmpty(libraryServerRelativeUrl))
        {
            var total = libraryServerRelativeUrl.TrimEnd('/').Length
                        + segments.Sum(s => s.Length + 1);   // each segment plus its leading '/'
            if (total > MaxServerRelativePathLength)
                return Loc.T("Pre_PathTooLong", total, MaxServerRelativePathLength);
        }
        return null;
    }

    // Makes leading/trailing whitespace visible in a message: each such character becomes "␣".
    private static string VisibleSpaces(string s)
    {
        int start = 0, end = s.Length;
        while (start < end && char.IsWhiteSpace(s[start])) start++;
        while (end > start && char.IsWhiteSpace(s[end - 1])) end--;
        return new string('␣', start) + s[start..end] + new string('␣', s.Length - end);
    }

    // Computes the TargetSubFolderPath for a file expanded from a folder job.
    // For library jobs the file's directory becomes the subfolder directly.
    // For folder jobs the source folder name is prepended to form the relative path.
    internal static string ComputeTargetSubFolder(
        string relativePath, string jobSourceName, bool isLibrary, string jobTargetSubFolderPath)
    {
        var fileDir     = System.IO.Path.GetDirectoryName(relativePath)?.Replace('\\', '/') ?? string.Empty;
        var relToParent = isLibrary
            ? fileDir
            : (string.IsNullOrEmpty(fileDir) ? jobSourceName : $"{jobSourceName}/{fileDir}");
        return string.IsNullOrEmpty(jobTargetSubFolderPath)
            ? relToParent
            : string.IsNullOrEmpty(relToParent)
                ? jobTargetSubFolderPath
                : $"{jobTargetSubFolderPath}/{relToParent}";
    }

    // Same shape as ComputeTargetSubFolder, but for an IsEmptyFolder entry: relativePath is already
    // the folder's OWN path (there's no filename to strip a directory from), so it's used as-is
    // rather than via GetDirectoryName.
    internal static string ComputeTargetFolderPath(
        string relativePath, string jobSourceName, bool isLibrary, string jobTargetSubFolderPath)
    {
        var relToParent = isLibrary
            ? relativePath
            : (string.IsNullOrEmpty(relativePath) ? jobSourceName : $"{jobSourceName}/{relativePath}");
        return string.IsNullOrEmpty(jobTargetSubFolderPath)
            ? relToParent
            : string.IsNullOrEmpty(relToParent)
                ? jobTargetSubFolderPath
                : $"{jobTargetSubFolderPath}/{relToParent}";
    }

    private static CopyResult CreateResult(CopyJob job) => new()
    {
        FileName   = job.SourceName,
        SourcePath = job.SourceDisplayPath,
        TargetPath = job.TargetDisplayPath
    };

    // Records that a file's permissions could NOT be copied (a lookup or call failed) on its own row.
    // The file's content copy is unaffected, so its Status is left alone — only the Permissions
    // column shows the failure, instead of the old silent skip that read as a clean Success.
    private static void MarkPermissionFailure(CopyResult row, string detail)
    {
        row.PermissionStatus  = CopyStatus.Failed;
        row.PermissionDetails = detail;
    }

    // Stamps the permission outcome onto the caller's own row when it has one (every per-FILE call
    // site already holds its CopyResult in scope — no need to search for it). Pass null for
    // folder-level results, which have no matching file row; this silently no-ops for those, same as
    // before, but without an O(n) (or O(n)+O(n) fallback) scan of the results collection per file —
    // on a large single-file selection with unique permissions per file, that scan was O(n²) overall.
    private static void AddPermissionRow(ObservableCollection<CopyResult> results, PermissionCopyResult perm, CopyResult? row)
    {
        string detail;
        CopyStatus status;
        if (perm.Error != null)
        {
            detail = perm.Error;
            status = CopyStatus.Failed;
        }
        else
        {
            detail = (perm.Applied == 1 ? Loc.T("Svc_OneRole") : Loc.T("Svc_RolesApplied", perm.Applied)) + perm.LeftOutText();
            // a role that could not be granted is a failure, even when others were
            status = perm.FailedRoles is { Count: > 0 } ? CopyStatus.Failed : CopyStatus.Success;
        }

        if (row == null) return;

        // No explicit dispatch needed: CopyResult's property setters already marshal to the UI
        // thread via Dispatcher.BeginInvoke (see CopyResult.OnPropertyChanged). A synchronous
        // Dispatcher.Invoke here was both redundant and a real hazard — up to maxParallel copy
        // threads plus the 8-wide folder/SPMI permission passes could all block on the dispatcher
        // queue at once, the same pattern that caused the UCEERR_RENDERTHREADFAILURE crash this
        // codebase already fixed once for CopyResult itself.
        row.PermissionStatus  = status;
        row.PermissionDetails = detail;
    }
}
