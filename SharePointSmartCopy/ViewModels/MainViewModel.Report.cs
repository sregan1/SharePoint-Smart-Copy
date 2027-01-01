using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Text;
using System.Windows.Data;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SpColumnDef = SharePointSmartCopy.Models.ColumnDefinition;

namespace SharePointSmartCopy.ViewModels;

// Partial class MainViewModel: Report. The shared fields, constructor and core setup live in MainViewModel.cs.
public partial class MainViewModel : ObservableObject
{
    // ── Step 5: Report ────────────────────────────────────────────────────────

    [RelayCommand]
    private void ExportFilesReport()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("VM_FilterCsvTxt"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(SourceUrl, TargetUrl, Settings.PrefixReportFilenamesWithSiteNames)}CopyReport_Files_{DateTime.Now:yyyyMMdd_HHmmss}.csv"
        };
        if (dlg.ShowDialog() != true) return;

        CsvReportExport.SaveWithSites(dlg.FileName, Loc.T("VM_CsvHeader"),
            CopyResults.Where(r => !r.IsPermissionResult).Select(r => ((string?)r.SiteLabel, CsvReportExport.Row(
                r.FileName, r.SourcePath, r.TargetPath, r.Status, r.VersionsCopied, r.ErrorMessage, r.PermissionStatus, r.PermissionDetails))));
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
    }

    // ── Pre-copy check results ────────────────────────────────────────────────
    // Items the check refused stay on the report (Failed rows carrying the reason, saved with the run).
    // The banner above the report summarizes them and lets the user save the list to work through.

    // The one-line verdict shown under the progress bar and again on the report: what was checked and how it came out.
    // Empty until the scan has finished. A clean check never interrupts the copy; this line is how it is seen.
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasPrecheckStatus))]
    [NotifyPropertyChangedFor(nameof(PrecheckPassed))]
    private string _precheckStatusText = string.Empty;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(PrecheckPassed))]
    private bool _precheckHasIssues;

    public bool HasPrecheckStatus => PrecheckStatusText.Length > 0;
    public bool PrecheckPassed    => HasPrecheckStatus && !PrecheckHasIssues;

    private void OnPrecheckResult((int Checked, int Flagged) r)
    {
        PrecheckHasIssues  = r.Flagged > 0;
        PrecheckStatusText = r.Flagged == 0
            ? Loc.T("Ui_PrecheckPassedLine", r.Checked)
            : Loc.T("Ui_PrecheckFlaggedLine", r.Flagged, r.Checked);
    }

    public int  PrecheckFlaggedCount => CopyResults.Count(r => r.IsPrecheckFlagged);
    public bool HasPrecheckFlagged   => PrecheckFlaggedCount > 0;

    [RelayCommand]
    private void SavePrecheckList()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("VM_FilterCsvTxt"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(SourceUrl, TargetUrl, Settings.PrefixReportFilenamesWithSiteNames)}PrecheckIssues_{DateTime.Now:yyyyMMdd_HHmmss}.csv"
        };
        if (dlg.ShowDialog() != true) return;
        CsvReportExport.SavePrecheckList(dlg.FileName, CopyResults
            .Where(r => r.IsPrecheckFlagged)
            .Select(r => new PrecheckIssue(r.SourcePath, r.TargetPath, r.ErrorMessage ?? string.Empty)));
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
    }

    // Set by the window: shows the flagged items and asks whether to copy the rest. Returns true to
    // carry on. Null (no window) means carry on without asking.
    public Func<IReadOnlyList<PrecheckIssue>, bool>? ConfirmPrecheckAction { get; set; }

    // Handed to CopyService.ExecuteAsync (CopyRunOptions.ConfirmPrecheckAsync). Runs on the UI thread
    // because it opens a dialog; the copy engine's scan thread waits here, so nothing is written yet.
    private Task<bool> ConfirmPrecheckAsync(IReadOnlyList<PrecheckIssue> issues) =>
        ConfirmPrecheckAction == null
            ? Task.FromResult(true)
            : System.Windows.Application.Current.Dispatcher.InvokeAsync(() => ConfirmPrecheckAction(issues)).Task;

    private bool CanExportVerificationReport() => !IsCopying && !IsVerifying && CopyJobs.Count > 0;

    [RelayCommand(CanExecute = nameof(CanExportVerificationReport))]
    private async Task ExportVerificationReportAsync()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("VM_FilterXlsx"),
            // "DeepVerificationReport_" when the deep Office-file pass is on, so the file is
            // distinguishable from a standard verification at a glance. Live checkbox state.
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(SourceUrl, TargetUrl, Settings.PrefixReportFilenamesWithSiteNames)}{(DeepVerifyOfficeFiles ? "Deep" : "")}VerificationReport_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        _verifyCts?.Dispose();
        _verifyCts   = new CancellationTokenSource();
        IsVerifying  = true;
        // Verification previously only appended to whatever log file a prior copy in this session had
        // already opened — running Verify on its own (no copy this session, or after reopening the app)
        // left zero on-disk record of the run, so a real failure had nothing to inspect afterward.
        // Give it its own log file, same pattern as StartCopyAsync.
        StartActivityLogFile();
        if (ActivityLogPath != null)
            PushActivity(Loc.T("VM_ActivityLogPath", ActivityLogPath));
        // (No crash journal here: a verification is not a copy run — it has no results of its own to recover.)
        // StatusMessage previously only ever got updated by scan progress below — once the scan
        // finished and the deep-verify pass started, its own progress messages (which DO arrive here
        // via onActivity/PushActivity, appended to the scrolling log) never replaced the single
        // status line, which stayed frozen on the last "found X source, Y target" text for the
        // entire deep-verify phase, making an actively-running verification look stalled. "⚠"-
        // prefixed messages (throttle waits, scan errors) are excluded — those are transient blips
        // that belong in the log, not overwriting the main status line on every occurrence.
        // Live checkbox state, not a settings re-read — see the field's own doc comment. Read up front
        // so every status/activity line below can label the run as "Deep verification" when the deep
        // Office-file pass is enabled, matching the checkbox the user ticked.
        bool deepVerify   = DeepVerifyOfficeFiles;
        string verifyName = deepVerify ? Loc.T("VM_DeepVerification") : Loc.T("VM_Verification");  // sentence-initial
        string verifyLow  = deepVerify ? Loc.T("VM_DeepVerificationLow") : Loc.T("VM_VerificationLow");  // mid-sentence
        string verifyIng  = deepVerify ? Loc.T("VM_DeepVerifying") : Loc.T("VM_Verifying");

        var onActivity = new Progress<string>(msg =>
        {
            PushActivity(msg);
            if (!msg.StartsWith('⚠'))
                StatusMessage = msg;
        });
        var onScanned  = new Progress<VerificationReportService.ScanProgress>(p =>
            StatusMessage = Loc.T("VM_VerifyScanProgress", verifyIng, p.SourceFilesFound, p.TargetFilesFound));

        try
        {
            StatusMessage = Loc.T("VM_VerifyRescanning", verifyLow);
            var roots  = VerificationRoot.FromCopyJobs(CopyJobs);
            var result = await _verificationReportService.RunAsync(
                roots, MaxParallelCopies, onActivity, onScanned, _verifyCts.Token, deepVerify, autoFixNames: _runAutoFixNames,
                linkFixedFiles: LinkFixing.All.Where(c => c.Outcome == LinkOutcome.Fixed && c.VerifyKey.Length > 0).Select(c => c.VerifyKey).Distinct(StringComparer.OrdinalIgnoreCase).ToList());
            StatusMessage = Loc.T("VM_VerifyWriting", verifyLow);
            // Off the UI thread: ClosedXML SaveAs is CPU-heavy on 100k+ row runs.
            await Task.Run(() => ExcelReportWriter.Write(dlg.FileName, result));

            int matched         = result.Comparison.Count(r => r.Status == ComparisonStatus.Match);
            int contentMismatch = result.Comparison.Count(r => r.Status == ComparisonStatus.ContentMismatch);
            int dateMismatch    = result.Comparison.Count(r => r.Status == ComparisonStatus.DateMismatch);
            int onlyInSource    = result.Comparison.Count(r => r.Status == ComparisonStatus.OnlyInSource);
            int onlyInTarget    = result.Comparison.Count(r => r.Status == ComparisonStatus.OnlyInTarget);
            int unverified      = result.Comparison.Count(r => r.Status == ComparisonStatus.Unverified);
            PushActivity(Loc.T("VM_VerifyComplete", verifyName, matched, contentMismatch, dateMismatch, onlyInSource, onlyInTarget)
                + (unverified > 0 ? Loc.T("VM_VerifyUnverified", unverified) : ""));
            PushActivity(Loc.T("VM_VerifyReportWritten", verifyName, dlg.FileName));
            if (result.ScanErrors.Count > 0)
                PushActivity(Loc.T("VM_VerifyScanErrors", result.ScanErrors.Count));
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            StatusMessage = string.Empty;
        }
        catch (OperationCanceledException) { StatusMessage = Loc.T("VM_VerifyCancelled", verifyName); PushActivity(Loc.T("VM_VerifyCancelled", verifyName)); }
        catch (Exception ex)
        {
            StatusMessage = Loc.T("VM_VerifyError", verifyName, ex.Message);
            PushActivity(Loc.T("VM_VerifyErrorWarn", verifyName, ex.Message));
        }
        finally { IsVerifying = false; }
    }

    [RelayCommand]
    private void CancelVerification() => _verifyCts?.Cancel();

    // ── Navigation ────────────────────────────────────────────────────────────

    // Set to true by MainViewModel.Demo.cs LoadDemoData(); always false in production.
    private bool _isDemoMode = false;
    public bool IsDemoMode => _isDemoMode;
    partial void AdvanceDemoToReport();  // implemented in MainViewModel.Demo.cs; no-op when absent

    [RelayCommand(CanExecute = nameof(CanGoBack))]
    private void Back()
    {
        if (CurrentStep == 3)
            ColumnMappings.Clear();
        // Leaving the progress/report steps invalidates the completed run: without this, Back →
        // change options → Next silently jumped to the OLD results ("case 3: if (IsCopyComplete)")
        // and the new options never ran, while the UI presented them as applied. Next now re-runs
        // the copy with whatever is currently selected.
        if (CurrentStep == 4 && IsCopyComplete && !IsUpdatingMetadata)
            IsCopyComplete = false;
        CurrentStep--;
    }

    private bool CanGoBack() => CurrentStep > 0 && !IsCopying;

    [RelayCommand(CanExecute = nameof(CanGoNext))]
    private void Next()
    {
        switch (CurrentStep)
        {
            case 0 when SourceConnected || IsDemoMode:
                CurrentStep = 1;
                if (!IsDemoMode) _ = LoadLibrariesAsync();
                break;
            case 1:
                OnPropertyChanged(nameof(IsItemSelectionActive));
                RebuildItemDestinations();
                RebuildSitePairs();
                CurrentStep = 2;
                break;
            case 2 when (TargetConnected && (NeedsTargetFolder ? SelectedTargetFolder != null : true)) || IsDemoMode:
                if (!IsDemoMode)
                {
                    if (NeedsTargetFolder) BuildCopyJobs();
                    // Item-level copies write into the chosen destination list (or a new one) —
                    // reflect that name in the preview's Destination Name column so what the
                    // user typed at the Target step is what the preview shows.
                    if (IsItemSelectionActive && ItemDestinationNodes.Count > 0)
                    {
                        foreach (var lib in ItemDestinationNodes)
                            if (!string.IsNullOrWhiteSpace(lib.EffectiveDestinationName))
                                lib.OverrideName = lib.EffectiveDestinationName;
                        OnPropertyChanged(nameof(LibraryPreviewItems));
                    }
                    // Eagerly load target columns for mapping dialog; store task so dialog can await it
                    _columnLoadTask = LoadTargetColumnsAsync();
                }
                CurrentStep = 3;
                break;
            case 3 when IsLibraryOrSiteScope || CopyJobs.Count > 0 || IsDemoMode:
                if (IsCopyComplete)
                {
                    // Copy already ran — navigate forward without re-running.
                    CurrentStep = 4;
                    break;
                }
                if (!IsDemoMode)
                {
                    Settings.PreferredCopyMode    = CopyMode;
                    var mode = _modeBeforeRetry ?? OverwriteMode;
                    Settings.OverwriteMode        = mode;
                    // Keep the legacy bool in sync for older builds reading the same file.
                    Settings.OverwriteFiles       = mode == Models.OverwriteMode.Overwrite;
                    Settings.CopyVersions         = CopyVersions;
                    Settings.CopyAllVersions      = CopyAllVersions;
                    Settings.MaxVersions          = MaxVersions;
                    Settings.MaxParallelCopies    = MaxParallelCopies;
                    Settings.CopyCustomColumns    = CopyCustomColumns;
                    Settings.CopyLibraryContent   = CopyLibraryContent;
                    Settings.RemapPageWebPartUrls = RemapPageWebPartUrls;
                    Settings.PreserveMetadata     = PreserveMetadata;
                    Settings.ReapplyFolderMetadataEveryRun = ReapplyFolderMetadataEveryRun;
                    Settings.KeepVersionLabels    = KeepVersionLabels;
                    Settings.AutoFixNames         = AutoFixNames;
                    Settings.FixLinks             = FixLinks;
                    Settings.CopySiteGroupMembers = CopySiteGroupMembers;
                    Settings.MatchSourcePermissions = MatchSourcePermissions;
                    Settings.CopySiteAppearance = CopySiteAppearance;
                    Settings.IncrementalChanges   = IncrementalChanges;
                    Settings.CopyNavigation       = CopyNavigation;
                    Settings.CopyLookupDependencies = CopyLookupDependencies;
                    Settings.CopyTermSets         = CopyTermSets;
                    Settings.CopyViews = CopyViews;
                    Settings.CopyListSettings = CopyListSettings;
                    Settings.CopyContentTypes = CopyContentTypes;
                    Settings.CopyColumnRules = CopyColumnRules;
                    Settings.CopyTemplates = CopyTemplates;
                    Settings.UpdateExistingStructure = UpdateExistingStructure;
                    Settings.CopySiteDefinitions = CopySiteDefinitions;
                    Settings.CopySiteSettings = CopySiteSettings;
                    Settings.Scope                = CopyScope;
                    Settings.Save();
                    _ = IsLibraryOrSiteScope ? StartLibraryCopyAsync() : StartCopyAsync();
                }
                CurrentStep = 4;
                break;
            case 4 when (IsCopyComplete && !IsUpdatingMetadata) || IsDemoMode:
                if (IsDemoMode) AdvanceDemoToReport();
                CurrentStep = 5;
                break;
        }
    }

    private bool CanGoNext() => IsDemoMode || CurrentStep switch
    {
        0 => SourceConnected,
        1 => IsSiteScope
               ? SourceConnected && !SiteWithNothingChosen()
               : SourceLibraries.Any(l => l.GetCheckedNodes().Any()),
        2 => TargetConnected && SitePairsReady() &&
             (NeedsTargetFolder ? SelectedTargetFolder != null : true) &&
             (!IsItemSelectionActive || (ItemDestinationNodes.Count > 0 && ItemDestinationNodes.All(n => n.HasValidDestination))),
        3 => (IsLibraryOrSiteScope || CopyJobs.Count > 0) && (IsCopyComplete || CopyOptionsProblem.Length == 0),
        4 => IsCopyComplete && !IsUpdatingMetadata,
        _ => false
    };

    // ── Helpers ───────────────────────────────────────────────────────────────

    private static string FormatDuration(TimeSpan ts)
    {
        if (ts.TotalHours >= 1)   return Loc.T("VM_DurationHMS", (int)ts.TotalHours, ts.Minutes, ts.Seconds);
        if (ts.TotalMinutes >= 1) return Loc.T("VM_DurationMS", (int)ts.TotalMinutes, ts.Seconds);
        return Loc.T("VM_DurationS", ts.Seconds);
    }

    // ── Crash journal (see RunJournal) ────────────────────────────────────────

    // Everything the folder-metadata pass reported (it finishes after the copy), kept for the saved report.
    private readonly List<string> _folderIssues = [];
    private void OnFolderIssue(string text)
    {
        lock (_folderIssues) { if (_folderIssues.Count < 500) _folderIssues.Add(text); }
    }
    private void ClearFolderIssues() { lock (_folderIssues) _folderIssues.Clear(); }
    // Called when what goes on after the copy (metadata pass, held-back settings) is done: saves the report again if that added anything, and
    // writes the audit line, which waited for the final numbers.
    private void FinishReport(bool changed)
    {
        bool any; lock (_folderIssues) any = _folderIssues.Count > 0;
        if (any) OnPropertyChanged(nameof(ReportVerdictText));
        if (any || changed) SaveReport();
        else WriteAuditIfWaiting();
    }

    // The audit line of a run whose metadata pass is (or was, when the window closes) still going on.
    private SavedReport? _auditWaiting;
    public void WriteAuditIfWaiting()
    {
        var report = _auditWaiting;
        _auditWaiting = null;
        if (report != null) WriteAudit(report);
    }

    private RunJournal? _journal;
    private readonly HashSet<CopyResult> _journaledResults = [];
    private System.Windows.Threading.DispatcherTimer? _journalTimer;

    private static SavedReportItem ToSavedItem(CopyResult r) => new()
    {
        FileName           = r.FileName,
        SourcePath         = r.SourcePath,
        TargetPath         = r.TargetPath,
        SiteLabel          = r.SiteLabel,
        Status             = r.Status,
        VersionsCopied     = r.VersionsCopied,
        VersionsTotal      = r.VersionsTotal,
        ErrorMessage       = r.ErrorMessage,
        IsPermissionResult = r.IsPermissionResult,
        PrecheckFlagged    = r.IsPrecheckFlagged,
        PermissionStatus   = r.PermissionStatus,
        PermissionDetails  = r.PermissionDetails,
        CustomFieldStatus  = r.CustomFieldStatus,
        CustomFieldDetails = r.CustomFieldDetails,
    };

    private List<SavedReportRoot> BuildSavedRoots() => CopyJobs.Select(j => new SavedReportRoot
    {
        SourceDriveId       = j.SourceDriveId,
        SourceItemId        = j.SourceItemId,
        SourceName          = j.SourceName,
        IsFolder            = j.IsFolder,
        IsLibrary           = j.IsLibrary,
        IsPage              = j.IsPage,
        TargetDriveId       = j.TargetDriveId,
        TargetParentItemId  = j.TargetParentItemId,
        TargetSubFolderPath = j.TargetSubFolderPath,
    }).ToList();

    // Starts journaling this run: a header now, then every finished row every few seconds. If the app
    // dies mid-run, the next launch turns what was journaled into an "Interrupted" History entry.
    private void BeginRunJournal()
    {
        EndRunJournal();
        _journaledResults.Clear();
        _journal = RunJournal.Start(new SavedReport
        {
            Id          = _runId,
            Timestamp   = _copyStartTime,
            SourceUrl   = SourceUrl,
            TargetUrl   = TargetUrl,
            CopyMode    = CopyMode,
            AutoFixNames = _runAutoFixNames,
            Roots       = BuildSavedRoots(),
            Interrupted = true,
        });
        if (_journal == null) return;

        _journalTimer ??= new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(15) };
        _journalTimer.Tick -= OnJournalTick;
        _journalTimer.Tick += OnJournalTick;
        _journalTimer.Start();
    }

    private void OnJournalTick(object? sender, EventArgs e) => FlushRunJournal();

    // Writes the rows that reached a final state since the last tick. Runs on the UI thread, where
    // CopyResults is only ever modified, and is cheap (a pass over the rows plus a small append).
    private void FlushRunJournal()
    {
        if (_journal == null) return;
        var finished = new List<SavedReportItem>();
        foreach (var r in CopyResults)
        {
            // Final states only: Pending rows have not started (most of a large run for a long time), and once
            // journaled a row is never written again, so a Pending entry would stay Pending in a recovered run.
            if (r.Status is CopyStatus.Copying or CopyStatus.Pending) continue;
            if (_journaledResults.Add(r)) finished.Add(ToSavedItem(r));
        }
        if (finished.Count > 0) _journal.Append(finished);
    }

    // Lets go of a journal whose run never saved its report; the file stays for the next start to recover.
    private void EndRunJournal()
    {
        _journalTimer?.Stop();
        var journal = _journal;
        _journal = null;
        journal?.Dispose();
    }

    // ── The verdict banner at the top of the report ───────────────────────────

    public bool ReportHasFailures => IsCopyComplete && (FailedCount > 0 || RunError != null);
    public bool ReportWasCanceled => IsCopyComplete && FailedCount == 0 && RunError == null && CancelledCount > 0;
    public bool ReportIsClean     => IsCopyComplete && RunError == null && FailedCount == 0 && CancelledCount == 0;

    // One sentence that says how the run ended and what to do about it.
    public string ReportVerdictText
    {
        get
        {
            var total = SuccessCount + FailedCount + SkippedCount + CancelledCount;
            return RunError != null   ? Loc.T("VM_VerdictRunError", RunError)
                 : FailedCount > 0    ? Loc.T("VM_VerdictFailures", FailedCount, total)
                 : CancelledCount > 0 ? Loc.T("VM_VerdictCanceled", CancelledCount, total)
                 : FolderIssuesSnapshot() is { Count: > 0 } notes
                                      ? Loc.T("VM_VerdictClean", total) + "  " + Loc.T("VM_ReportNotesLine", notes.Count, notes[0].Length > 140 ? notes[0][..140] + "..." : notes[0])
                 : Loc.T("VM_VerdictClean", total);
        }
    }

    // The outcome in numbers, for the completion line on the progress page (the sentence above is written for the report page's buttons).
    public string CopyOutcomeText => RunError != null
        ? Loc.T("VM_OutcomeRunError", SuccessCount, FailedCount, SkippedCount)
        : FailedCount > 0
        ? Loc.T("VM_OutcomeFailures", SuccessCount, FailedCount, SkippedCount)
        : CancelledCount > 0
            ? Loc.T("VM_OutcomeCanceled", SuccessCount, CancelledCount, SkippedCount)
            : Loc.T("VM_OutcomeClean", SuccessCount, SkippedCount);
    public string CopyOutcomeGlyph => RunError != null || FailedCount > 0 || CancelledCount > 0 ? "" : "";

    private void NotifyReportVerdict()
    {
        OnPropertyChanged(nameof(CopyOutcomeText));
        OnPropertyChanged(nameof(CopyOutcomeGlyph));
        OnPropertyChanged(nameof(ReportHasFailures));
        OnPropertyChanged(nameof(ReportWasCanceled));
        OnPropertyChanged(nameof(ReportIsClean));
        OnPropertyChanged(nameof(ReportVerdictText));
    }

    // ── Retry what failed ─────────────────────────────────────────────────────

    // Shown on the report when something failed. It goes back to the Start step with "Copy if newer" chosen: everything that was copied is
    // then skipped as up to date, so only what failed (or is missing) is copied again, into the same target.
    public bool ShowRetryFailed => IsCopyComplete && !IsUpdatingMetadata && !IsDemoMode && (FailedCount > 0 || RunError != null);

    // What was chosen before a retry switched to If newer: that is what is remembered for the next start, until another choice is made.
    private OverwriteMode? _modeBeforeRetry;

    [RelayCommand]
    private void RetryFailed()
    {
        if (!ShowRetryFailed) return;
        var chosen = _modeBeforeRetry ?? OverwriteMode;
        OverwriteMode    = Models.OverwriteMode.IfNewer;
        _modeBeforeRetry = chosen;
        IsCopyComplete = false;
        CurrentStep    = 3;
        OnPropertyChanged(nameof(ShowRetryFailed));
        NotifyReportVerdict();
    }

    // ── Throttling during a run ───────────────────────────────────────────────

    private string _lastThrottleSummary = string.Empty;
    private int _throttleEvents;
    private long _throttleWaitTicks;
    private void OnRunThrottled(TimeSpan delay, int attempt, int max, string? reason)
    {
        Interlocked.Increment(ref _throttleEvents);
        Interlocked.Add(ref _throttleWaitTicks, delay.Ticks);
    }
    private void BeginThrottleCount()
    {
        _throttleEvents = 0; _throttleWaitTicks = 0;
        SpService.Throttled -= OnRunThrottled;
        SpService.Throttled += OnRunThrottled;
    }
    // One line for the whole run (copy and import phases, not only the scan): how often SharePoint or Graph said "slow down" and for how long.
    private string EndThrottleCount()
    {
        SpService.Throttled -= OnRunThrottled;
        var events = Volatile.Read(ref _throttleEvents);
        if (events == 0) return string.Empty;
        var waited = TimeSpan.FromTicks(Volatile.Read(ref _throttleWaitTicks));
        var text = Loc.T("VM_ThrottleSummary", events, FormatDuration(waited));
        PushActivity(text);
        return text;
    }

    private List<string> FolderIssuesSnapshot() { lock (_folderIssues) return [.. _folderIssues]; }

    // "Copy only what changed": what was deleted, renamed or moved at the source since the last run, one row each. The target is not changed.
    private string _sourceChangesText = string.Empty;
    private void AddSourceChanges()
    {
        var changes = _copyService.TakeSourceChanges();
        if (changes.Count == 0) return;
        // what the copy of the old path is called at the target, written like the other rows' target paths
        static string OldTarget(CopyJob job, string folder, string path)
        {
            if (job.TargetLibraryServerRelativeUrl is not { Length: > 0 } library) return $"{job.TargetDisplayPath.TrimEnd('/')}/{path}";
            var origin = Uri.TryCreate(job.TargetSiteUrl, UriKind.Absolute, out var u) ? u.GetLeftPart(UriPartial.Authority) : string.Empty;
            return origin + "/" + string.Join('/', new[] { library, folder, path }.Select(p => p.Trim('/')).Where(p => p.Length > 0));
        }
        foreach (var (job, folder, change) in changes)
        {
            var newest = change.NewPath.Length > 0 ? change.NewPath : change.OldPath;
            CopyResults.Add(new CopyResult
            {
                FileName          = newest[(newest.LastIndexOf('/') + 1)..],
                SourcePath        = job.SourceDisplayPath.TrimEnd('/') + "/" + newest,
                TargetPath        = OldTarget(job, folder, change.OldPath),
                SourceSize        = 0,
                Status            = CopyStatus.Skipped,
                IsLibraryCreation = true,
                ErrorMessage      = change.Kind switch
                {
                    SourceChangeKind.Deleted  => Loc.T("Delta_RowDeleted"),
                    SourceChangeKind.MovedOut => Loc.T("Delta_RowMovedOut"),
                    _                         => Loc.T("Delta_RowRenamed", change.OldPath),
                },
            });
        }
        _sourceChangesText = Loc.T("Delta_RowsSummary", changes.Count(c => c.Change.Kind == SourceChangeKind.Deleted), changes.Count(c => c.Change.Kind != SourceChangeKind.Deleted));
        PushActivity(_sourceChangesText);
        OnFolderIssue(_sourceChangesText);   // a note on the report and in History
    }

    // One line per run in the audit log (a report that is saved again adds none).
    private string _auditedRun = string.Empty;
    private void WriteAudit(SavedReport report)
    {
        if (_auditedRun == report.Id) return;
        _auditedRun = report.Id;
        var many = report.Sites.Count > 1;
        var problem = AuditLog.Write(new AuditLog.Entry
        {
            RunId = report.Id, Started = report.Timestamp, Duration = report.Duration, Kind = CopyScope.ToString(),
            SourceAccount = SignedInUser, TargetAccount = IsMultiTenant ? TargetSignedInUser : SignedInUser,
            Source  = many ? string.Join(" ", report.Sites.Select(s => s.SourceUrl)) : report.SourceUrl,
            Target  = many ? string.Join(" ", report.Sites.Select(s => s.TargetUrl)) : report.TargetUrl,
            Options = $"Mode={report.CopyMode}; Existing={OverwriteMode}; Versions={CopyVersions}; Permissions={(CopyPermissions && MatchSourcePermissions ? "MatchSource" : CopyPermissions)}; OnlyChanges={IncrementalChanges && IsFilesScope}",
            Copied  = report.SuccessCount, Failed = report.FailedCount, Skipped = report.SkippedCount, Canceled = report.CancelledCount, Problem = report.RunError,
        });
        if (problem == null) return;
        PushActivity(problem);
        OnFolderIssue(problem);
    }

    private void SaveReport()
    {
        try
        {
            var report = new SavedReport
            {
                Id           = _runId,
                Timestamp    = _copyStartTime,
                Duration     = DateTimeOffset.Now - _copyStartTime,
                // Real addresses (the first site's, for a multi-site run): the report file name and Verify use them. What the History
                // list shows for a multi-site run comes from Sites (SavedReportSummary.SourceDisplay).
                SourceUrl    = SourceUrl,
                TargetUrl    = TargetUrl,
                SuccessCount   = SuccessCount,
                FailedCount    = FailedCount,
                SkippedCount   = SkippedCount,
                CancelledCount = CancelledCount,
                RunError       = RunError ?? string.Empty,
                TotalCount     = TotalCount,
                TotalSize      = HasKnownTotalSize ? _bytesFinalTally : 0,
                CopyMode     = CopyMode,
                AutoFixNames = _runAutoFixNames,
                LinksFixed   = LinkFixing.FixedCount,
                LinksLeft    = LinkFixing.LeftCount,
                LinkFixedFiles = LinkFixing.All.Where(c => c.Outcome == LinkOutcome.Fixed && c.VerifyKey.Length > 0).Select(c => c.VerifyKey).Distinct(StringComparer.OrdinalIgnoreCase).ToList(),
                HasLinkReport = LinkFixing.All.Count > 0,
                Items        = CopyResults.Select(ToSavedItem).ToList(),
                Sites        = _runSitePairs.Select(p => new SavedReportSite { Label = p.Label, SourceUrl = p.SourceUrl, TargetUrl = p.TargetUrl, Status = p.RunStatus, Summary = p.Summary }).ToList(),
                Roots        = BuildSavedRoots(),
                // Kept with the run so History can offer "Map unresolved users" later, not just this screen.
                UnresolvedUsers = [.. SpService.Unresolved.Snapshot()],
                ThrottleSummary = _lastThrottleSummary,
            };
            if (IsUpdatingMetadata) _auditWaiting = report; else { _auditWaiting = null; WriteAudit(report); }
            // The run error first, so History shows it on the run's own line.
            report.Notes = RunError == null ? FolderIssuesSnapshot() : [Loc.T("VM_VerdictRunError", RunError), .. FolderIssuesSnapshot()];
            var links = report.HasLinkReport ? LinkFixing.CsvLines().ToList() : null;
            _lastLinkReportRunId = report.Id;
            RefreshLinkReportState();
            // Written in the background: a report with 100,000 rows used to freeze the window for seconds.  The full report supersedes the
            // journal, but only once it is really on disk.
            FlushRunJournal();
            _journalTimer?.Stop();
            var journal = _journal;
            _journal = null;
            ReportHistoryService.SaveInBackground(report, links, saved => { if (saved) journal?.Complete(); else journal?.Dispose(); });
        }
        catch { /* non-critical */ }
    }

    private static string BuildPath(SharePointNode node)
    {
        var parts   = new List<string>();
        var current = (SharePointNode?)node;
        while (current != null)
        {
            parts.Insert(0, current.Name);
            current = current.Parent;
        }
        return string.Join("/", parts);
    }

    // Returns the path of `node` relative to `libraryRoot` by walking the parent chain.
    // Returns empty string when node IS the library root.
    private static string BuildRelativePath(SharePointNode node, SharePointNode libraryRoot)
    {
        var parts   = new List<string>();
        var current = node;
        while (current != null && current != libraryRoot)
        {
            parts.Insert(0, current.Name);
            current = current.Parent;
        }
        return string.Join("/", parts);
    }

}
