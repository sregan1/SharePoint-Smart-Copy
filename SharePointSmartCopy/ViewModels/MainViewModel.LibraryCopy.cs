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

// Partial class MainViewModel: Copy. The shared fields, constructor and core setup live in MainViewModel.cs.
// Partial class MainViewModel: LibraryCopy.
public partial class MainViewModel : ObservableObject
{
    // The last step of a Library or Site run, after every file and metadata pass: IsUpdatingMetadata stays on until it is done, so the window
    // asks before closing and a scheduled job waits for it.  The report is then saved again with what it found.
    private async Task FinishStructureAsync()
    {
        var rows = CopyResults.Count;
        try { await ApplyDeferredStructureSettingsAsync(); }
        catch (Exception ex) { OnFolderIssue(ex.Message); PushActivity(ex.Message); }
        finally
        {
            MetadataEta        = string.Empty;
            IsUpdatingMetadata = false;
            if (IsCopyComplete)   // otherwise the end of the run saves the report
            {
                if (CopyResults.Count != rows)
                {
                    TotalCount = CopyResults.Count;
                    OnPropertyChanged(nameof(SuccessCount));
                    OnPropertyChanged(nameof(FailedCount));
                    OnPropertyChanged(nameof(ShowRetryFailed));
                    NotifyReportVerdict();
                }
                FinishReport(CopyResults.Count != rows);
            }
        }
    }

    // Also after a stopped run: without it, files that wait for approval at the source would stay visible to everyone at the target.
    private async Task ApplyDeferredStructureSettingsAsync()
    {
        List<string> settingNotes;
        try { settingNotes = await _libraryCopyService.ApplyPendingSettingsAsync(); }
        catch (Exception ex) { settingNotes = [ex.Message]; }
        if (settingNotes.Count > 0)
        {
            foreach (var note in settingNotes) PushActivity(note);
            CopyResults.Add(new CopyResult
            {
                FileName          = Loc.T("VM_ApprovalSettingsTitle"),
                SourcePath        = string.Empty,
                TargetPath        = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : TargetUrl.TrimEnd('/'),
                Status            = CopyStatus.Failed,
                ErrorMessage      = string.Join(" ", settingNotes.Take(6)),
                IsLibraryCreation = true,
                SiteLabel         = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : string.Empty,
            });
        }

        // Managed metadata: term sets copied to the target, and how many values were remapped or left out.
        var (taxRemapped, taxSkipped) = SpService.TaxonomyStats;
        if (_libraryCopyService.TermStoreNotes.Count > 0 || taxRemapped + taxSkipped > 0)
        {
            foreach (var note in _libraryCopyService.TermStoreNotes) PushActivity(note);   // the row below shows only the first few
            var parts = new List<string>(_libraryCopyService.TermStoreNotes.Take(6));
            if (_libraryCopyService.TermsFailed > 0) parts.Insert(0, Loc.T("Svc_Term_FailedCount", _libraryCopyService.TermsFailed));
            if (taxRemapped + taxSkipped > 0) parts.Add(Loc.T("VM_TaxonomySummary", taxRemapped, taxSkipped));
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(new CopyResult
            {
                FileName          = Loc.T("VM_TaxonomySummaryTitle"),
                SourcePath        = string.Empty,
                TargetPath        = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : TargetUrl.TrimEnd('/'),
                Status            = taxSkipped > 0 || _libraryCopyService.TermsFailed > 0 ? CopyStatus.Failed : CopyStatus.Success,
                ErrorMessage      = string.Join(" ", parts),
                IsLibraryCreation = true,
                SiteLabel         = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : string.Empty,
            }));
        }

        AddDatesInUtc();

        // One summary line for lookup values (matched by item ID where the item was copied in this run).
        var (byId, byText, unresolved) = SpService.LookupStats;
        if (byId + byText + unresolved > 0)
        {
            var text = Loc.T("VM_LookupSummary", byId, byText, unresolved);
            if (SpService.LookupThresholdFailures > 0) text += " " + Loc.T("VM_LookupThreshold", SpService.LookupThresholdFailures);
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(new CopyResult
            {
                FileName          = Loc.T("VM_LookupSummaryTitle"),
                SourcePath        = string.Empty,
                TargetPath        = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : TargetUrl.TrimEnd('/'),
                Status            = unresolved > 0 ? CopyStatus.Failed : CopyStatus.Success,
                ErrorMessage      = text,
                IsLibraryCreation = true,
                SiteLabel         = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : string.Empty,
            }));
        }
    }


    // Dates that were written without the time zone of the target site, in a run of any scope.
    private void AddDatesInUtc()
    {
        if (SpService.DatesInUtc > 0)
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(new CopyResult
            {
                FileName          = Loc.T("VM_DatesInUtcTitle"),
                SourcePath        = string.Empty,
                TargetPath        = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : TargetUrl.TrimEnd('/'),
                Status            = CopyStatus.Failed,
                ErrorMessage      = Loc.T("VM_DatesInUtc", SpService.DatesInUtc),
                IsLibraryCreation = true,
                SiteLabel         = _runSitePairs.Count > 1 ? Loc.T("VM_AllSites") : string.Empty,
            }));
    }

    private async Task StartLibraryCopyAsync()
    {
        if (!ConfirmUserMapping()) return;
        await PrepareVersionLabelsForRunAsync();
        IsCopying      = true;
        IsCopyComplete = false;
        CopyDuration   = string.Empty;
        CopyResults.Clear();
        ResultFilter     = ResultFilterKind.All;
        FileResultFilter = ResultFilterKind.All;
        _copyStartTime = DateTimeOffset.Now;
        _runId         = ReportHistoryService.NewId(_copyStartTime);
        _copyEndTime   = null;
        // Library / site runs get the same crash journal as a file copy (SaveReport completes it), and the
        // same fresh "people the target can't find" log.
        BeginRunLog();
        AddMissingJobParts();
        BeginRunJournal();
        SpService.Unresolved.Clear();
        SpService.ClearLookupCache();   // lookup values resolve against the target as it is NOW
        _libraryCopyService.ResetTermStoreRun();
        _permissionCopyService.MatchSource = MatchSourcePermissions;
        _libraryCopyService.CopyTermSets = CopyTermSets;
        _libraryCopyService.Structure = new LibraryCopyService.StructureOptions
        {
            Views = CopyViews, ListSettings = CopyListSettings, ContentTypes = CopyContentTypes, ColumnRules = CopyColumnRules,
            UpdateExisting = UpdateExistingStructure, Templates = CopyTemplates, SiteDefinitions = CopySiteDefinitions, Navigation = CopyNavigation, SiteSettings = CopySiteSettings,
        };
        _libraryCopyService.TermStore = new TermStoreCopyService(AuthService, IsMultiTenant ? TargetAuthService : AuthService);

        _copyCts?.Dispose();
        _copyCts = new CancellationTokenSource();

        var progressTimer = new System.Windows.Threading.DispatcherTimer
        {
            Interval = TimeSpan.FromMilliseconds(400)
        };
        progressTimer.Tick += (_, _) => UpdateProgress();
        progressTimer.Start();

        // Library/Site scope can copy content into MULTIPLE libraries in sequence below, each via its
        // own _copyService.ExecuteAsync call — and each of those launches its own detached (fire-and-
        // forget) folder-metadata pass that outlives the ExecuteAsync call itself. This method used to
        // pass no onMetadataDone at all, so IsUpdatingMetadata never went true here: the run was
        // declared complete (IsReadyForReport/CanGoNext gate open) and the app could be closed while
        // folder dates/authors/permissions were still being written in the background, and a Back→Next
        // re-entry could dispose the still-running pass's CancellationTokenSource out from under it
        // (B6). pendingMetadataPasses starts at 1 as a scheduling sentinel — released in the outer
        // `finally` below — so IsUpdatingMetadata can't flip back to false mid-loop just because one
        // library's pass happened to finish before the next library's copy even starts.
        _metadataStartTime      = DateTimeOffset.Now;
        IsMetadataCancelled     = false;
        IsUpdatingMetadata      = false;
        int  pendingMetadataPasses = 1;
        bool anyMetadataCancelled  = false;
        void OnOneMetadataPassDone(bool completed)
        {
            if (!completed) anyMetadataCancelled = true;
            if (Interlocked.Decrement(ref pendingMetadataPasses) == 0)
            {
                if (anyMetadataCancelled) IsMetadataCancelled = true;
                else MetadataElapsedTime = FormatDuration(DateTimeOffset.Now - _metadataStartTime);
                // Content approval and require check-out are switched on only now, after every file and the metadata passes
                // are done: on the empty new list they would have changed how the copy's own writes behave.
                IsUpdatingMetadata = true;
                _ = FinishStructureAsync();
            }
        }
        IProgress<bool>? MakeMetadataProgress()
        {
            if (!CopyLibraryContent) return null;
            IsUpdatingMetadata = true;
            Interlocked.Increment(ref pendingMetadataPasses);
            return new Progress<bool>(OnOneMetadataPassDone);
        }

        _makeMetadataProgress = MakeMetadataProgress;
        // One pass per source/target site pair (a single-site copy is one pass). Everything below up to the loop is that pass.
        var pairs     = BuildRunSitePairs();
        var multiSite = pairs.Count > 1;
        ResetRunSiteState();
        ClearFolderIssues();
        BeginThrottleCount();
        _lastThrottleSummary = string.Empty;
        _runSitePairs = multiSite ? pairs : [];
        // Every pair's addresses, so a link from one copied site to another points at the copy (navigation, page web parts, sibling lookups).
        SharePointService.SiteUrlMap.Clear();
        if (multiSite)
            foreach (var p in pairs)
                if (!string.IsNullOrWhiteSpace(p.SourceUrl) && !string.IsNullOrWhiteSpace(p.TargetUrl))
                    SharePointService.SiteUrlMap[p.SourceUrl.TrimEnd('/')] = p.TargetUrl.TrimEnd('/');
        if (multiSite)
        {
            foreach (var p in pairs) RunSiteStatus.Add(p);
            SiteFilterOptions.Add(Loc.T("VM_AllSites"));
            foreach (var p in pairs) SiteFilterOptions.Add(p.Label);
            SiteResultFilter = Loc.T("VM_AllSites");
            foreach (var p in pairs) { p.RunStatus = string.Empty; p.Summary = string.Empty; }
        }
        NotifyMultiSiteChanged();
        _currentSiteLabel = string.Empty;
        System.Collections.Specialized.NotifyCollectionChangedEventHandler stampSite = (_, e) =>
        {
            if (!multiSite || e.NewItems == null) return;
            foreach (CopyResult r in e.NewItems)
                if (string.IsNullOrEmpty(r.SiteLabel)) r.SiteLabel = _currentSiteLabel;
            // The results views already filtered these rows when they were added, before the label was set: with one site picked in the
            // filter they would stay hidden until the filter changed again.
            RefreshSiteFilteredViews();
        };
        CopyResults.CollectionChanged += stampSite;


        try
        {
            await new SiteRunService(this, SpService, _libraryCopyService, _copyService, _permissionCopyService, _copyCts).RunPairsAsync(pairs, multiSite);
            _runReachedEnd = true;
        }
        catch (OperationCanceledException)
        {
            StatusMessage = Loc.T("VM_CopyCancelled");
            // The sites that were never reached.
            foreach (var p in pairs.Where(p => multiSite && string.IsNullOrEmpty(p.RunStatus))) p.RunStatus = Loc.T("VM_SiteRunCancelled");
        }
        catch (Exception ex)              { SetRunError(Loc.T("VM_LibraryCopyError", ex.Message), ex); }
        finally
        {
            CopyResults.CollectionChanged -= stampSite;
            if (multiSite) SelectRunPair(pairs[0]);
            SharePointService.SiteUrlMap.Clear();
            NotifyMultiSiteChanged();
            // Release the scheduling sentinel (see its declaration above) now that every
            // MakeMetadataProgress() call this run will ever make has already happened — on any exit
            // path (success, cancellation, or exception). If no library/page copy ever ran, this is
            // the ONLY decrement and IsUpdatingMetadata (never set true) stays false, unchanged from
            // before. If at least one detached folder-metadata pass is still running, this drops the
            // count without zeroing it, so IsUpdatingMetadata correctly stays true until that pass's
            // own onMetadataDone callback brings the count the rest of the way to zero.
            OnOneMetadataPassDone(true);

            _copyEndTime   = DateTimeOffset.Now;
            progressTimer.Stop();
            await FlushVersionLabelGatesAsync();
            EndRunControls();
            IsCopying      = false;
            IsCopyComplete = true;
            TotalCount     = CopyResults.Count;
            CopyDuration   = FormatDuration(_copyEndTime.Value - _copyStartTime);
            UpdateProgress();
            OnPropertyChanged(nameof(SuccessCount));
            OnPropertyChanged(nameof(FailedCount));
            OnPropertyChanged(nameof(SkippedCount));
            OnPropertyChanged(nameof(CancelledCount));
            OnPropertyChanged(nameof(FileTotalCount));
            OnPropertyChanged(nameof(FileSuccessCount));
            OnPropertyChanged(nameof(FileFailedCount));
            OnPropertyChanged(nameof(FileSkippedCount));
            OnPropertyChanged(nameof(FileCancelledCount));
            OnPropertyChanged(nameof(CustomFieldWarningCount));
            _lastThrottleSummary = EndThrottleCount();
            OnPropertyChanged(nameof(ShowRetryFailed));
            NotifyReportVerdict();
            SaveReport();
        }
    }

    // ── Multi-site runs ───────────────────────────────────────────────────────

    // The site pairs picked for a Site-scope run. Empty = single-site copy of SourceUrl into TargetUrl.
    public ObservableCollection<SitePair> SitePairs { get; } = [];
    private List<SitePair> _runSitePairs = [];
    private bool _applyingPair;

    // The pairs one run will copy: the picked list for Site scope, otherwise the single connected pair.
    private List<SitePair> BuildRunSitePairs()
    {
        if (IsSiteScope && SitePairs.Count > 0)
        {
            // the tree may have been changed after the pairs were built
            foreach (var p in SitePairs)
                if (AvailableSites.FirstOrDefault(c => c.Url.TrimEnd('/').Equals(p.SourceUrl.TrimEnd('/'), StringComparison.OrdinalIgnoreCase)) is { } choice) p.Selection = SelectionFor(choice);
            return [.. SitePairs];
        }
        var single = new SitePair { SourceUrl = SourceUrl, SourceSiteId = SourceSiteId, TargetUrl = TargetUrl, TargetSiteId = TargetSiteId };
        if (IsSiteScope && AvailableSites.FirstOrDefault(c => c.Url.TrimEnd('/').Equals(SourceUrl.Trim().TrimEnd('/'), StringComparison.OrdinalIgnoreCase)) is { } only) single.Selection = SelectionFor(only);
        return [single];
    }

    // Points the run's source/target fields at one pair. The URL setters would otherwise treat this as the user retyping the
    // target (DisconnectTarget), so that reaction is suppressed while a pair is being applied.
    private void SelectRunPair(SitePair pair)
    {
        _applyingPair = true;
        try
        {
            SourceUrl    = pair.SourceUrl;
            SourceSiteId = pair.SourceSiteId;
            TargetUrl    = pair.TargetUrl;
            TargetSiteId = pair.TargetSiteId;
        }
        finally { _applyingPair = false; }
    }
}
