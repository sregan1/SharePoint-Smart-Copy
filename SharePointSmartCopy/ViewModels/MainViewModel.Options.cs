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

// Partial class MainViewModel: Options. The shared fields, constructor and core setup live in MainViewModel.cs.
public partial class MainViewModel : ObservableObject
{
    // ── Copy Scope ────────────────────────────────────────────────────────────

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsFilesScope))]
    [NotifyPropertyChangedFor(nameof(IsLibraryScope))]
    [NotifyPropertyChangedFor(nameof(IsSiteScope))]
    [NotifyPropertyChangedFor(nameof(IsPagesScope))]
    [NotifyPropertyChangedFor(nameof(IsLibraryOrSiteScope))]
    [NotifyPropertyChangedFor(nameof(IsFilesOrPagesScope))]
    [NotifyPropertyChangedFor(nameof(NeedsTargetFolder))]
    [NotifyPropertyChangedFor(nameof(IsItemSelectionActive))]
    [NotifyPropertyChangedFor(nameof(ShowLibrarySummaryLine))]
    [NotifyPropertyChangedFor(nameof(ShowLibraryFullCopyMapping))]
    [NotifyPropertyChangedFor(nameof(LibrarySummaryCount))]
    [NotifyPropertyChangedFor(nameof(LibraryPreviewItems))]
    [NotifyPropertyChangedFor(nameof(EffectiveCopyCustomColumns))]
    [NotifyPropertyChangedFor(nameof(CustomFieldColumnWidth))]
    [NotifyPropertyChangedFor(nameof(CustomFieldDetailsColumnWidth))]
    [NotifyPropertyChangedFor(nameof(ShowFileCopyOptions))]
    [NotifyCanExecuteChangedFor(nameof(NextCommand))]
    private CopyScope _copyScope = CopyScope.Files;

    public bool IsFilesScope         => CopyScope == CopyScope.Files;
    public bool IsLibraryScope       => CopyScope == CopyScope.Library;
    public bool IsSiteScope          => CopyScope == CopyScope.Site;
    public bool IsPagesScope         => CopyScope == CopyScope.Pages;
    public bool IsLibraryOrSiteScope => CopyScope is CopyScope.Library or CopyScope.Site;
    public bool IsFilesOrPagesScope  => CopyScope is CopyScope.Files or CopyScope.Pages;
    public bool NeedsTargetFolder      => CopyScope is CopyScope.Files or CopyScope.Pages;
    // True when item-level selection is active: either individual items are checked (partial),
    // or a list is in items-only mode (IsChecked == null).
    public bool IsItemSelectionActive  =>
        CopyScope == CopyScope.Library && (
            SourceLibraries.Any(lib => lib.IsCustomList && lib.IsChecked == null) ||
            SourceLibraries.Any(lib => lib.Children.Any(c => c.Type == NodeType.ListItem && c.IsChecked == true)));

    // True when the Site scope summary text should be shown (whole-site copy, not individual items).
    public bool ShowLibrarySummaryLine => IsSiteScope && !IsItemSelectionActive;
    // True when the Library/List full-copy mapping button should be shown.
    public bool ShowLibraryFullCopyMapping => IsLibraryScope && !IsItemSelectionActive;

    // For Library scope: count of checked library nodes. For Site scope: count of all loaded libraries.
    // Count of whole libraries/lists selected (not individual items).
    public int LibrarySummaryCount => IsSiteScope
        ? SourceLibraries.Count
        : SourceLibraries.SelectMany(l => l.GetCheckedNodes()).Count(n => n.Type == NodeType.Library);

    // Count of individually selected list items (partial or items-only selection).
    public int SelectedItemCount => SourceLibraries
        .SelectMany(l => l.Children)
        .Count(c => c.Type == NodeType.ListItem && c.IsChecked == true);

    // Best-effort total size for the Files/Pages-scope preview header. Graph's children listing
    // already returns an aggregate Size for folders (not just files), so this is accurate without
    // a recursive walk — but CopyJob.SourceSize itself stays null until the copy-time enumeration
    // walk (see CopyJob.cs), so this reads the originally-checked SharePointNodes instead. Blank
    // (not a misleading partial sum) when any checked node's size isn't known yet, or when nothing
    // sized is selected — e.g. Library/Site scope, where sizes aren't known until copy time.
    public string CopyPreviewTotalSizeDisplay
    {
        get
        {
            var nodes = SourceLibraries.SelectMany(l => l.GetCheckedNodes())
                .Where(n => n.Type is NodeType.File or NodeType.Folder)
                .ToList();
            if (nodes.Count == 0 || nodes.Any(n => n.Size == null)) return string.Empty;
            return $" ({SizeFormatter.FormatBytes(nodes.Sum(n => n.Size ?? 0))})";
        }
    }

    // Libraries shown in the Options step preview for Library/Site scope.
    // The null (items-only) state only has meaning for custom lists — a stray null on
    // any other node type must not surface a phantom entry here.
    public IEnumerable<SharePointNode> LibraryPreviewItems => IsSiteScope
        ? SourceLibraries
        : SourceLibraries.Where(n => n.IsChecked == true
              || (n.IsCustomList && n.IsChecked == null)
              || (n.IsCustomList && n.Children.Any(c => c.Type == NodeType.ListItem && c.IsChecked == true)));

    // One sentence for the footer of the options step: what Start Copy is about to do.
    public string StartCopySummary
    {
        get
        {
            // Shown only on the options step and only when Next/Start is allowed (empty text hides it).
            if (CurrentStep != 3 || !string.IsNullOrEmpty(NextBlockedReason)) return string.Empty;
            string what;
            if (IsFilesOrPagesScope)
                what = Loc.T("VM_StartSummaryItems", CopyJobs.Count, CopyPreviewTotalSizeDisplay);
            else if (IsSiteScope && SitePairs.Count > 1)
                what = Loc.T("VM_StartSummarySites", SitePairs.Count);
            else if (IsSiteScope)
                what = Loc.T("VM_StartSummaryWholeSite");
            else
                what = Loc.T("VM_StartSummaryLibraries", LibrarySummaryCount);
            var summary = Loc.T("VM_StartSummary", what, SitePair.ShortUrl(SourceUrl), SitePair.ShortUrl(TargetUrl));
            // Only what differs from the defaults is named: a line that lists the usual settings every time is not read.
            var exists = OverwriteMode switch
            {
                OverwriteMode.Overwrite => Loc.T("VM_StartSummaryOverwrite"),
                OverwriteMode.IfNewer   => Loc.T("VM_StartSummaryIfNewer"),
                OverwriteMode.KeepBoth  => Loc.T("VM_StartSummaryKeepBoth"),
                _                       => null,
            };
            if (exists != null) summary += " " + Loc.T("VM_StartSummaryExists", exists);
            if (IsSiteScope && SharedTargetsText.Length > 0) summary += " " + SharedTargetsText.Replace("\n", " ");
            if (BuildCopyFilter() is { } active) summary += " " + Loc.T("Flt_Summary", active.Describe());
            // the opt-in options live under Advanced options: a set one is named here so it is never a surprise
            var extras = new List<string>();
            if (CopyPermissions && MatchSourcePermissions) extras.Add(Loc.T("Ui_MatchPermissions"));
            if (FixLinks) extras.Add(Loc.T("Ui_FixLinks"));
            if (IncrementalChanges && IsFilesScope) extras.Add(Loc.T("Ui_IncrementalChanges"));
            if (ParseSpeedLimit(SpeedLimitMbText) > 0) extras.Add(Loc.T("Ui_SpeedLimit"));
            if (!string.IsNullOrWhiteSpace(RunWindowFromText) && !string.IsNullOrWhiteSpace(RunWindowToText)) extras.Add(Loc.T("Ui_OnlyBetween") + " " + RunWindowFromText + "-" + RunWindowToText);
            return extras.Count > 0 ? summary + " " + Loc.T("VM_StartSummaryExtras", string.Join(", ", extras)) : summary;
        }
    }

    // What the administrator turned off (AdminPolicy): the controls are disabled, and a value that comes from saved settings or a job is not kept.
    public bool   CanChooseOverwrite    => !AdminPolicy.Current.BlockOverwrite;
    public bool   CanCopyPermissions    => !AdminPolicy.Current.BlockPermissionCopy;
    partial void OnCopyPermissionsChanged(bool value) { if (value && !CanCopyPermissions) CopyPermissions = false; }

    partial void OnOverwriteModeChanged(OverwriteMode value)
    {
        _modeBeforeRetry = null;
        if (value == OverwriteMode.Overwrite && !CanChooseOverwrite) { OverwriteMode = OverwriteMode.Skip; return; }
        OnPropertyChanged(nameof(StartCopySummary));
    }

    // Called from code-behind when any source node check state changes.
    public void NotifySelectionChanged()
    {
        foreach (var site in AvailableSites) if (site.ContentLoaded) site.RefreshContentSummary();
        NextCommand.NotifyCanExecuteChanged();
        OnPropertyChanged(nameof(IsItemSelectionActive));
        OnPropertyChanged(nameof(ShowLibrarySummaryLine));
        OnPropertyChanged(nameof(ShowLibraryFullCopyMapping));
        OnPropertyChanged(nameof(LibrarySummaryCount));
        OnPropertyChanged(nameof(SelectedItemCount));
        OnPropertyChanged(nameof(CopyPreviewTotalSizeDisplay));
        OnPropertyChanged(nameof(StartCopySummary));
        OnPropertyChanged(nameof(LibraryPreviewItems));
        NextCommand.NotifyCanExecuteChanged();
    }

    // ── Step 3: Options ───────────────────────────────────────────────────────

    [ObservableProperty] private OverwriteMode _overwriteMode = OverwriteMode.Skip;
    [ObservableProperty] private bool _copyVersions = true;
    [ObservableProperty] private bool _copyAllVersions = true;
    [ObservableProperty] private int _maxVersions = 10;

    // Versions to replay per list item follow the file version options: 0 = none, otherwise the number of latest versions (int.MaxValue = all).
    private int ListItemVersionLimit => !CopyVersions ? 0 : CopyAllVersions ? int.MaxValue : Math.Max(1, MaxVersions);
    [ObservableProperty] private int _maxParallelCopies = 4;
    [ObservableProperty] private CopyMode _copyMode = CopyMode.MigrationApi;
    [ObservableProperty] private ObservableCollection<CopyJob> _copyJobs = [];

    // New options
    [ObservableProperty] private bool _preserveMetadata = true;
    // When false, folder date/author repair is limited to folders receiving new files this run (faster
    // repeated incremental runs). Only meaningful while PreserveMetadata is on. See AppSettings.
    [ObservableProperty] private bool _reapplyFolderMetadataEveryRun = true;
    // Keep a published file at 1.0 while its original Editor/Modified are written (minor versions off on the target library for that write).
    // Repair invalid names and paths at the destination instead of skipping those items (NameSanitizer).
    // Point links to copied content at the copy (opt-in): LinkFixing.
    [ObservableProperty] private bool _fixLinks;
    // Site scope + Copy permissions: also copy group members, custom permission levels and site collection administrators.
    [ObservableProperty] private bool _copySiteGroupMembers;
    // With Copy permissions: also take away access the source does not give (PermissionCopyService.MatchSource).
    [ObservableProperty] private bool _matchSourcePermissions;
    // Site scope: also copy the site logo and hub association.
    [ObservableProperty] private bool _copySiteAppearance;
    // Copy only what changed since the last run (Files scope; a first run copies everything and keeps a change bookmark of the source).
    [ObservableProperty] private bool _incrementalChanges;
    [ObservableProperty] private bool _autoFixNames;
    private bool _runAutoFixNames;
    [ObservableProperty] private bool _keepVersionLabels;
    // Only the Migration API mode can use it: see SharePointService.VersionLabels.
    public bool CanKeepVersionLabels => PreserveMetadata && CopyMode == CopyMode.MigrationApi;
    partial void OnPreserveMetadataChanged(bool value) => OnPropertyChanged(nameof(CanKeepVersionLabels));
    partial void OnCopyModeChanged(CopyMode value) => OnPropertyChanged(nameof(CanKeepVersionLabels));

    // ── Run controls: Pause / Resume, a speed limit, a daily time window (see CopyRunControl) ──
    [ObservableProperty] private string _speedLimitMbText = string.Empty;
    [ObservableProperty] private string _runWindowFromText = string.Empty;
    [ObservableProperty] private string _runWindowToText = string.Empty;
    [ObservableProperty] private string _runControlStatus = string.Empty;
    [ObservableProperty] private bool _isRunPaused;

    partial void OnSpeedLimitMbTextChanged(string value) { RunControlsChanged(); OnPropertyChanged(nameof(StartCopySummary)); }
    partial void OnFixLinksChanged(bool value) => OnPropertyChanged(nameof(StartCopySummary));
    partial void OnIncrementalChangesChanged(bool value) => OnPropertyChanged(nameof(StartCopySummary));
    partial void OnRunWindowFromTextChanged(string value) => RunControlsChanged();
    partial void OnRunWindowToTextChanged(string value) => RunControlsChanged();
    private void RunControlsChanged() { OnPropertyChanged(nameof(RunControlsProblem)); NextCommand.NotifyCanExecuteChanged(); }

    private static long ParseSpeedLimit(string text) =>
        double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.CurrentCulture, out var mb) && mb > 0 ? (long)(mb * 1024 * 1024) : 0;
    private static TimeOnly? ParseTimeOfDay(string text) =>
        TimeOnly.TryParse(text, System.Globalization.CultureInfo.CurrentCulture, out var t) ? t : null;

    // A value was typed but cannot be read: said under the card, and no copy starts until it is corrected (see CopyOptionsProblem).
    public string RunControlsProblem => RunControlsProblemOf(SpeedLimitMbText, RunWindowFromText, RunWindowToText);

    internal static string RunControlsProblemOf(string speedLimit, string windowFrom, string windowTo)
    {
        if (!string.IsNullOrWhiteSpace(speedLimit) && ParseSpeedLimit(speedLimit) == 0) return Loc.T("Run_BadSpeed", speedLimit);
        var from = !string.IsNullOrWhiteSpace(windowFrom); var to = !string.IsNullOrWhiteSpace(windowTo);
        if (from != to) return Loc.T("Run_WindowNeedsBoth");
        if (from && (ParseTimeOfDay(windowFrom) == null || ParseTimeOfDay(windowTo) == null)) return Loc.T("Run_BadTime");
        return string.Empty;
    }

    private void ApplyRunControls()
    {
        var from = ParseTimeOfDay(RunWindowFromText); var to = ParseTimeOfDay(RunWindowToText);
        CopyRunControl.Configure(ParseSpeedLimit(SpeedLimitMbText), from, to);
        CopyRunControl.StateChanged -= OnRunControlChanged;
        CopyRunControl.StateChanged += OnRunControlChanged;
        OnRunControlChanged();
    }

    private void OnRunControlChanged()
    {
        void Update() { IsRunPaused = CopyRunControl.IsPaused; RunControlStatus = CopyRunControl.StatusText; }
        var dispatcher = System.Windows.Application.Current?.Dispatcher;
        if (dispatcher == null || dispatcher.CheckAccess()) Update(); else dispatcher.BeginInvoke(Update);
    }

    [CommunityToolkit.Mvvm.Input.RelayCommand]
    private void PauseResume()
    {
        if (CopyRunControl.IsPaused) CopyRunControl.Resume(); else CopyRunControl.Pause();
    }

    // Called when a Files-scope copy ends: the change bookmark moves forward only when everything the run listed was copied or skipped.
    private void CommitDeltaIfClean()
    {
        if (!IncrementalChanges || _copyService.PendingDeltaCount == 0) return;
        // "Every row is fine" also holds for no rows at all, so the run must have reached its end too.
        var clean = _runReachedEnd && RunError == null && !(_copyCts?.IsCancellationRequested ?? false) && CopyResults.All(r => r.Status is CopyStatus.Success or CopyStatus.Skipped);
        if (clean) { var saved = _copyService.CommitDeltaStates(); if (saved > 0) PushActivity(Loc.T("Delta_Saved")); }
        else { _copyService.DiscardDeltaStates(); PushActivity(Loc.T("Delta_NotSaved")); }
    }

    // Called when a copy ends: nothing stays paused or limited for the next one.
    private void EndRunControls() { CopyRunControl.Reset(); LinkFixing.End(); OnRunControlChanged(); }

    // Before a copy starts: the option for this run, the size reads of the site picker stopped (they would compete with the copy for
    // SharePoint's request budget), and any library an earlier run left switched to major-only turned back on.
    private async Task PrepareVersionLabelsForRunAsync()
    {
        _runAutoFixNames = AutoFixNames;   // what this run uses: saved with its report so Verify compares the repaired names
        SpService.KeepVersionLabels = KeepVersionLabels && CanKeepVersionLabels;
        ApplyRunControls();
        // Incremental changes lists only changed files, so a file that already exists must be allowed to update: "Skip" would ignore every change.
        if (IncrementalChanges && IsFilesScope && OverwriteMode == Models.OverwriteMode.Skip) OverwriteMode = Models.OverwriteMode.IfNewer;
        LinkFixing.Begin(FixLinks);                                  // "Fix links": a clean map and log for this run
        LinkFixing.Map.SetSourceHost(SourceUrl);
        RefreshLinkReportState();
        CancelSiteSizeReads();
        try { await SpService.RestorePendingMinorVersionsAsync(); }
        catch (Exception) { /* a stale entry (a deleted site, another tenant) must never stop a copy from starting */ }
    }
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(EffectiveCopyCustomColumns))]
    [NotifyPropertyChangedFor(nameof(CanConfigureMappings))]
    [NotifyPropertyChangedFor(nameof(CustomFieldColumnWidth))]
    [NotifyPropertyChangedFor(nameof(CustomFieldDetailsColumnWidth))]
    private bool _copyCustomColumns = false;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ShowFileCopyOptions))]
    [NotifyCanExecuteChangedFor(nameof(NextCommand))]   // the filter counts only while content is copied
    private bool _copyLibraryContent = true;
    [ObservableProperty] private bool _remapPageWebPartUrls = true;
    [ObservableProperty] private bool _copyNavigation = true;
    [ObservableProperty] private bool _copyLookupDependencies = true;
    [ObservableProperty] private bool _copyTermSets;
    [ObservableProperty] private bool _copyViews = true;
    [ObservableProperty] private bool _copyListSettings = true;
    [ObservableProperty] private bool _copyContentTypes = true;
    [ObservableProperty] private bool _copyColumnRules = true;
    [ObservableProperty] private bool _updateExistingStructure;
    [ObservableProperty] private bool _copyTemplates = true;
    [ObservableProperty] private bool _copySiteDefinitions = true;

    // "N of M selected" for the collapsed Structure header: the standard options that apply to this scope. Term sets and
    // "update existing lists" are opt-ins and not counted.
    public string StructureCountText
    {
        get
        {
            var flags = new List<bool> { CopyViews, CopyListSettings, CopyContentTypes, CopyColumnRules, CopyTemplates };
            if (IsSiteScope) flags.AddRange([CopySiteDefinitions, CopyNavigation, CopySiteSettings]);
            if (IsLibraryScope) flags.Add(CopyLookupDependencies);
            return Loc.T("Ui_StructCount", flags.Count(f => f), flags.Count);
        }
    }

    private static readonly HashSet<string> StructureFlagNames =
    [
        nameof(CopyViews), nameof(CopyListSettings), nameof(CopyContentTypes), nameof(CopyColumnRules), nameof(CopyTemplates),
        nameof(CopySiteDefinitions), nameof(CopyNavigation), nameof(CopySiteSettings), nameof(CopyLookupDependencies),
        nameof(IsSiteScope), nameof(IsLibraryScope),
    ];

    protected override void OnPropertyChanged(System.ComponentModel.PropertyChangedEventArgs e)
    {
        base.OnPropertyChanged(e);
        if (e.PropertyName != null && StructureFlagNames.Contains(e.PropertyName)) OnPropertyChanged(nameof(StructureCountText));
    }

    // "Select all" checks the standard structure options only. Term sets (extra Graph permission) and
    // "update existing lists" (overwrites target views and settings) are deliberate opt-ins.
    [RelayCommand]
    private void SelectAllStructure()
    {
        CopyViews = CopyListSettings = CopyContentTypes = CopyColumnRules = CopyTemplates = true;
        CopyLookupDependencies = true;
        CopySiteDefinitions = CopyNavigation = CopySiteSettings = true;
    }

    [RelayCommand]
    private void SelectNoneStructure()
    {
        CopyViews = CopyListSettings = CopyContentTypes = CopyColumnRules = CopyTemplates = false;
        CopyLookupDependencies = false;
        CopySiteDefinitions = CopyNavigation = CopySiteSettings = false;
        CopyTermSets = false;
        UpdateExistingStructure = false;
    }
    [ObservableProperty] private bool _copySiteSettings = true;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(PermColumnWidth))]
    [NotifyPropertyChangedFor(nameof(PermDetailsColumnWidth))]
    private bool _copyPermissions = false;
    public ObservableCollection<ColumnMapping> ColumnMappings { get; } = [];

    // Library, Site, and Pages scopes always copy all custom column values; Files scope uses the checkbox.
    public bool EffectiveCopyCustomColumns => IsLibraryOrSiteScope || IsPagesScope || CopyCustomColumns;

    // File-level options (overwrite, versions, permissions) apply in Files scope, and in
    // Library/Site scope only when library content is being copied.
    public bool ShowFileCopyOptions => IsFilesScope || (IsLibraryOrSiteScope && CopyLibraryContent);

    // Mapping configuration requires columns loaded and (in Files scope) the opt-in checkbox.
    public bool CanConfigureMappings => IsColumnsReady && CopyCustomColumns;
    public IReadOnlyList<SpColumnDef> SourceColumns => _sourceColumns;
    public IReadOnlyList<SpColumnDef> TargetColumns => _targetColumns;

    // Item-level copies: one mapping context per selected source list (empty for every other scope).
    internal List<ListMappingContext> ListMappingContexts { get; } = [];

    public string MappingButtonLabel
    {
        get
        {
            if (ListMappingContexts.Count > 0)
            {
                var listTotal = ListMappingContexts.Sum(c => c.SourceColumns.Count);
                var all       = ListMappingContexts.SelectMany(c => c.Mappings).ToList();
                if (all.Count == 0)
                    return listTotal > 0 ? Loc.T("VM_ConfigureMappingsCount", listTotal) : Loc.T("VM_ConfigureMappings");
                var listUnmatched = all.Count(m => m.Status == MappingStatus.Unmatched);
                return listUnmatched > 0
                    ? Loc.T("VM_ConfigureMappingsUnmatched", listUnmatched, listTotal)
                    : Loc.T("VM_ConfigureMappingsMapped", all.Count - listUnmatched, listTotal);
            }

            var total = _sourceColumns.Count;
            if (ColumnMappings.Count == 0)
                return total > 0 ? Loc.T("VM_ConfigureMappingsCount", total) : Loc.T("VM_ConfigureMappings");

            var unmatched = ColumnMappings.Count(m => m.Status == MappingStatus.Unmatched);
            var mapped    = ColumnMappings.Count - unmatched;
            return unmatched > 0
                ? Loc.T("VM_ConfigureMappingsUnmatched", unmatched, total)
                : Loc.T("VM_ConfigureMappingsMapped", mapped, total);
        }
    }

    public void BuildCopyJobs()
    {
        CopyJobs.Clear();
        if (SelectedTargetFolder == null) return;

        // Find the library ancestor to get its server-relative URL for Migration API mode
        var libraryNode = SelectedTargetFolder;
        while (libraryNode.Parent != null)
            libraryNode = libraryNode.Parent;

        // Compute the subfolder path relative to the library root by walking the parent chain.
        // ServerRelativePath is only populated on library root nodes, so we use node names instead.
        var subFolderRelPath = BuildRelativePath(SelectedTargetFolder, libraryNode);

        var sourceSiteUrl = SourceUrl.TrimEnd('/');
        var targetSiteUrl = SelectedTargetFolder.SiteUrl.TrimEnd('/');

        foreach (var lib in SourceLibraries)
        {
            foreach (var node in lib.GetCheckedNodes())
            {
                var isLibrary = node.Type == NodeType.Library;

                // When the source is a whole library, copy its contents directly into the
                // target folder — no wrapper folder with the library's name.
                var targetDisplayPath = isLibrary
                    ? (string.IsNullOrEmpty(subFolderRelPath)
                        ? $"{targetSiteUrl}/{libraryNode.Name}"
                        : $"{targetSiteUrl}/{libraryNode.Name}/{subFolderRelPath}")
                    : (string.IsNullOrEmpty(subFolderRelPath)
                        ? $"{targetSiteUrl}/{libraryNode.Name}/{node.Name}"
                        : $"{targetSiteUrl}/{libraryNode.Name}/{subFolderRelPath}/{node.Name}");

                var job = new CopyJob
                {
                    SourceDriveId                  = node.DriveId,
                    SourceItemId                   = node.Id,
                    SourceName                     = node.Name,
                    // The file's size from the listing: without it every individually picked file counted as "size unknown", so each went
                    // through the 2-slot large-file gate whatever the Parallel Copies setting said.
                    SourceSize                     = node.Type == NodeType.File ? node.Size : null,
                    SourceSiteUrl                  = sourceSiteUrl,
                    SourceDisplayPath              = $"{sourceSiteUrl}/{BuildPath(node)}",
                    TargetDriveId                  = SelectedTargetFolder.DriveId,
                    TargetParentItemId             = libraryNode.Id,
                    TargetSubFolderPath            = subFolderRelPath,
                    TargetSiteId                   = SelectedTargetFolder.SiteId,
                    TargetSiteUrl                  = SelectedTargetFolder.SiteUrl,
                    TargetDisplayPath              = targetDisplayPath,
                    TargetLibraryServerRelativeUrl = libraryNode.ServerRelativePath ?? string.Empty,
                    IsFolder                       = node.Type != NodeType.File,
                    IsLibrary                      = isLibrary,
                    // a page picked inside a folder of the library is a page too, not only the ones listed at the top
                    IsPage                         = node.Type == NodeType.File && (node.IsPage || IsPagesScope) && node.Name.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase),
                };
                CopyJobs.Add(job);
            }
        }
    }

    // The copy jobs of saved roots (a History entry's, or a saved job's), connected to the sites now open in the wizard.
    private async Task<List<CopyJob>> BuildJobsFromRootsAsync(IEnumerable<SavedReportRoot> roots)
    {
        var sourceSite = SourceUrl.TrimEnd('/');
        var targetSite = TargetUrl.TrimEnd('/');
        var jobs = new List<CopyJob>();
        var sizeGate = new SemaphoreSlim(8);
        var sizeReads = new List<Task>();
        foreach (var root in roots)
        {
            // Connect lists the source libraries in the background, so in a multi-tenant copy their sign-in may not be known yet.
            if (IsMultiTenant)
            {
                Router.RegisterDrive(root.SourceDriveId, AuthService);
                Router.RegisterDrive(root.TargetDriveId, TargetAuthService);
            }
            var libraryRelUrl = await SpService.GetLibraryServerRelativeUrlAsync(root.TargetDriveId) ?? string.Empty;
            var libraryName   = libraryRelUrl.TrimEnd('/').Split('/').LastOrDefault() ?? string.Empty;
            var sub           = root.TargetSubFolderPath;
            // Same display-path shapes BuildCopyJobs produces.
            var targetDisplay = root.IsLibrary
                ? (string.IsNullOrEmpty(sub) ? $"{targetSite}/{libraryName}" : $"{targetSite}/{libraryName}/{sub}")
                : (string.IsNullOrEmpty(sub) ? $"{targetSite}/{libraryName}/{root.SourceName}" : $"{targetSite}/{libraryName}/{sub}/{root.SourceName}");
            var job = new CopyJob
            {
                SourceDriveId                  = root.SourceDriveId,
                SourceItemId                   = root.SourceItemId,
                SourceName                     = root.SourceName,
                SourceSiteUrl                  = sourceSite,
                SourceDisplayPath              = $"{sourceSite}/{root.SourceName}",
                TargetDriveId                  = root.TargetDriveId,
                TargetParentItemId             = root.TargetParentItemId,
                TargetSubFolderPath            = sub,
                TargetSiteId                   = TargetSiteId,
                TargetSiteUrl                  = targetSite,
                TargetDisplayPath              = targetDisplay,
                TargetLibraryServerRelativeUrl = libraryRelUrl,
                IsFolder                       = root.IsFolder,
                IsLibrary                      = root.IsLibrary,
                IsPage                         = root.IsPage,
            };
            jobs.Add(job);
            if (!root.IsFolder && !root.IsLibrary) sizeReads.Add(ReadSizeAsync(job));
        }
        await Task.WhenAll(sizeReads);
        return jobs;

        // The size as it is now (the file may have grown since the selection was saved): without it the file counts as "size unknown".
        async Task ReadSizeAsync(CopyJob job)
        {
            await sizeGate.WaitAsync();
            try { job.SourceSize = (await SpService.GetFileMetadataAsync(job.SourceDriveId, job.SourceItemId)).Size; }
            catch (Exception) { /* the copy itself reports a file that cannot be read */ }
            finally { sizeGate.Release(); }
        }
    }

    // Resumes a file-selection run from History (typically one that was interrupted): reconnects both
    // sites, rebuilds the copy jobs from the run's saved roots, switches to "Copy if newer", and lands
    // on the Options step so the user can review and press Next. Files the earlier run already copied
    // are skipped by the Copy-if-newer check, so only what is missing or changed is transferred.
    // Returns false (after setting a status message) if a site could not be connected.
    public async Task<bool> ResumeFromReportAsync(SavedReportSummary report)
    {
        if (IsCopying || report.Roots.Count == 0) return false;

        // Start from a clean wizard so nothing from an earlier run in this window leaks in.
        IsCopyComplete = false;
        ColumnMappings.Clear();
        UseIdentityMapping(null);
        CopyScope = CopyScope.Files;
        SourceUrl = report.SourceUrl;
        TargetUrl = report.TargetUrl;

        await ConnectSourceCommand.ExecuteAsync(null);
        if (!SourceConnected) { CurrentStep = 0; return false; }
        await ConnectTargetCommand.ExecuteAsync(null);
        if (!TargetConnected) { CurrentStep = 2; return false; }

        var jobs = await BuildJobsFromRootsAsync(report.Roots);
        CopyJobs.Clear();
        foreach (var job in jobs) CopyJobs.Add(job);
        OverwriteMode = Models.OverwriteMode.IfNewer;
        StatusMessage = Loc.T("VM_ResumeReady", jobs.Count);
        CurrentStep   = 3;
        NextCommand.NotifyCanExecuteChanged();
        return true;
    }

}
