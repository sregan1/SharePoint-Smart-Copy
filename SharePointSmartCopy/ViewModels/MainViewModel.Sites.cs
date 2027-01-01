using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows.Data;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// A site offered in the Site-scope picker (found by search, or added by its URL).
public partial class SiteChoice : ObservableObject
{
    public override string ToString() => Title;   // what a screen reader calls the row
    [ObservableProperty] private string _title = string.Empty;
    [ObservableProperty] private string _url = string.Empty;
    [ObservableProperty] private bool _isChecked;
    // The site the user connected on the first step: always part of the run, so it cannot be unticked.
    public bool IsConnectedSource { get; init; }

    // The storage the site collection uses, in bytes: null until read, SizeUnknown when it could not be read (no permission).
    [ObservableProperty] private long? _storageBytes;
    [ObservableProperty] private bool _sizeUnknown;
    partial void OnStorageBytesChanged(long? value) => OnPropertyChanged(nameof(SizeText));
    partial void OnSizeUnknownChanged(bool value) => OnPropertyChanged(nameof(SizeText));
    // "Choose what to copy": the site's libraries as a tree, loaded when the row is opened. Not loaded = the whole site is copied.
    public ObservableCollection<SharePointNode> Libraries { get; } = [];
    [ObservableProperty] private bool _contentLoaded;
    [ObservableProperty] private bool _isLoadingContent;
    [ObservableProperty] private string _contentError = string.Empty;
    // "Only 2 of 5 libraries..." once the choice is narrower than the whole site; empty otherwise.
    [ObservableProperty] private string _contentSummary = string.Empty;
    // The tree was opened and nothing is left ticked: the site would copy none of its libraries and lists. Blocks Next on the Browse step.
    [ObservableProperty] private bool _nothingSelected;

    // null = the whole site; otherwise the libraries and folders ticked in the tree.
    public ContentSelection? BuildSelection()
    {
        if (!ContentLoaded) return null;
        var sel = new ContentSelection();
        var restricted = false;
        var lists = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var lib in Libraries)
        {
            // a custom list is all or nothing here (its items are not picked in the site tree)
            if (lib.IsCustomList) { if (lib.IsChecked != false) lists.Add(lib.Name); else restricted = true; continue; }
            if (lib.IsChecked == true) { sel.Libraries[lib.Name] = null; continue; }
            restricted = true;
            var paths = lib.GetCheckedNodes().Where(n => !ReferenceEquals(n, lib)).Select(RelativePath).ToList();
            if (paths.Count > 0) sel.Libraries[lib.Name] = paths;
        }
        if (!restricted) return null;
        sel.ListTitles = lists;
        return sel;
    }

    private static string RelativePath(SharePointNode node)
    {
        var parts = new List<string>();
        for (var n = node; n.Parent != null; n = n.Parent) parts.Insert(0, n.Name);
        return string.Join("/", parts);
    }

    public void RefreshContentSummary()
    {
        var sel = BuildSelection();
        NothingSelected = sel != null && sel.Libraries.Count == 0 && (sel.ListTitles?.Count ?? 0) == 0;
        ContentSummary = sel == null ? string.Empty : Loc.T("Sel_Summary", sel.Libraries.Count, Libraries.Count(l => !l.IsCustomList), sel.ChoiceCount,
            sel.ListTitles?.Count ?? 0, Libraries.Count(l => l.IsCustomList));
    }

    // The site search listed it but it cannot be opened (deleted and still indexed, or no access): it cannot be picked.
    [ObservableProperty] private bool _isUnreachable;
    partial void OnIsUnreachableChanged(bool value) => OnPropertyChanged(nameof(SizeText));
    public string SizeText => IsUnreachable ? Loc.T("Ui_SiteNotReachable") : StorageBytes is { } b ? SizeFormatter.FormatBytes(b) : SizeUnknown ? Loc.T("Ui_SiteSizeUnknown") : "\u2026";
}

// Partial class MainViewModel: Sites. Choosing several source sites for one Site-scope run and mapping each to a target site.
public partial class MainViewModel
{
    public ObservableCollection<SiteChoice> AvailableSites { get; } = [];

    private ICollectionView? _availableSitesView;
    public ICollectionView AvailableSitesView
    {
        get
        {
            if (_availableSitesView == null)
            {
                _availableSitesView = CollectionViewSource.GetDefaultView(AvailableSites);
                _availableSitesView.Filter = o =>
                    string.IsNullOrWhiteSpace(SiteFilter) ||
                    (o is SiteChoice s && (s.Title.Contains(SiteFilter, StringComparison.CurrentCultureIgnoreCase) ||
                                           s.Url.Contains(SiteFilter, StringComparison.CurrentCultureIgnoreCase)));
            }
            return _availableSitesView;
        }
    }

    [ObservableProperty] private string _siteFilter = string.Empty;
    [ObservableProperty] private string _siteAddUrl = string.Empty;
    [ObservableProperty] private string _sitesStatus = string.Empty;
    [ObservableProperty] private bool _isSearchingSites;
    [ObservableProperty] private bool _isAddingSite;
    [ObservableProperty] private bool _isCheckingSitePairs;

    partial void OnSiteFilterChanged(string value) => AvailableSitesView.Refresh();

    public int SelectedSiteCount => AvailableSites.Count(s => s.IsChecked || s.IsConnectedSource);

    // The storage of the ticked sites, so a run is not started on a bigger chunk of data than meant. A subsite reports the storage of its
    // whole site collection, so a site and its own subsite both ticked count that storage twice.
    public string SelectedSitesSizeText
    {
        get
        {
            var picked = AvailableSites.Where(s => s.IsChecked || s.IsConnectedSource).ToList();
            var known = picked.Where(s => s.StorageBytes != null).Sum(s => s.StorageBytes!.Value);
            var pending = picked.Count(s => s.StorageBytes == null);
            return SizeFormatter.FormatBytes(known) + (pending > 0 ? " " + Loc.T("VM_SitesSizeMore", pending) : string.Empty);
        }
    }

    private void OnSiteChoiceChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SiteChoice.IsChecked)) OnPropertyChanged(nameof(SelectedSiteCount));
        if (e.PropertyName is nameof(SiteChoice.IsChecked) or nameof(SiteChoice.StorageBytes) or nameof(SiteChoice.SizeUnknown))
            OnPropertyChanged(nameof(SelectedSitesSizeText));
    }

    // Reads a site's storage in the background (a few at a time); the list is usable while the sizes arrive.
    private readonly SemaphoreSlim _siteSizeGate = new(4);
    private CancellationTokenSource _siteSizeCts = new();
    private void CancelSiteSizeReads()
    {
        _siteSizeCts.Cancel();
        _siteSizeCts = new CancellationTokenSource();
    }
    private async void QueueSiteSize(SiteChoice choice)
    {
        var ct = _siteSizeCts.Token;
        try
        {
            await Task.Yield();   // let the caller finish adding the choice to the list first
            await _siteSizeGate.WaitAsync(ct);
            try
            {
                if (ct.IsCancellationRequested || !AvailableSites.Contains(choice)) return;   // canceled, or removed while it waited its turn
                var bytes = await SpService.GetSiteStorageBytesAsync(choice.Url, ct);
                if (ct.IsCancellationRequested) return;
                if (bytes != null) choice.StorageBytes = bytes;
                else
                {
                    choice.SizeUnknown = true;
                    await MarkIfUnreachableAsync(choice);
                }
            }
            finally { _siteSizeGate.Release(); }
        }
        catch (OperationCanceledException) { }
        catch (Exception) { choice.SizeUnknown = true; }
    }

    // A site whose size could not be read is opened once to see whether it is there at all. One that is not found (deleted but still in the
    // site search) is marked "not reachable", unticked and cannot be picked; any other failure leaves it as it was.
    private async Task MarkIfUnreachableAsync(SiteChoice choice)
    {
        if (choice.IsConnectedSource) return;
        try { await SpService.GetSiteIdAsync(choice.Url.TrimEnd('/')); }
        catch (Exception ex) when (ex is Microsoft.Graph.Models.ODataErrors.ODataError { ResponseStatusCode: 404 }
            || ex.Message.Contains(Loc.T("Svc_Sp_CouldNotFindSite", string.Empty).Trim(), StringComparison.OrdinalIgnoreCase))
        {
            choice.IsChecked = false;
            choice.IsUnreachable = true;
        }
        catch (Exception) { }
    }

    // The multi-site mapping is shown on the Target step only when more than the connected site is picked.
    public bool HasMultipleSites => IsSiteScope && SitePairs.Count > 1;

    // True while and after a multi-site run: the results show a Site filter and per-site status.
    public bool IsMultiSiteRun => _runSitePairs.Count > 1;
    // The sites of the run with how each one is going, shown above the results of a multi-site run.
    public ObservableCollection<SitePair> RunSiteStatus { get; } = [];
    private void NotifyMultiSiteChanged()
    {
        OnPropertyChanged(nameof(IsMultiSiteRun));
        OnPropertyChanged(nameof(SiteColumnWidth));
    }
    // The Site column of the report grid takes no room when the run was not a multi-site one.
    public double SiteColumnWidth => IsMultiSiteRun ? 140 : 0;
    public ObservableCollection<string> SiteFilterOptions { get; } = [];
    [ObservableProperty] private string _siteResultFilter = string.Empty;

    // Clears everything a multi-site run leaves behind (the Site filter, its choices, the pair list of the run), so the next run, of
    // any scope, starts clean. Without it a Files run after a multi-site run kept the combo box, and with a site picked hid every row.
    private void ResetRunSiteState()
    {
        _runSitePairs = [];
        SiteFilterOptions.Clear();
        SiteResultFilter = string.Empty;
        RunSiteStatus.Clear();
        NotifyMultiSiteChanged();
    }

    private bool _siteRefreshQueued;
    // Re-applies the results filters, when a specific site is picked (otherwise a new row can never be hidden by the site). Queued, so a
    // burst of rows costs one refresh.
    private void RefreshSiteFilteredViews()
    {
        if (string.IsNullOrEmpty(SiteResultFilter) || SiteResultFilter == Loc.T("VM_AllSites") || _siteRefreshQueued) return;
        _siteRefreshQueued = true;
        System.Windows.Application.Current.Dispatcher.BeginInvoke(() =>
        {
            _siteRefreshQueued = false;
            CopyResultsView.Refresh();
            FileResultsView.Refresh();
        });
    }

    private bool MatchesSite(CopyResult r)
        => string.IsNullOrEmpty(SiteResultFilter) || SiteResultFilter == Loc.T("VM_AllSites") || r.SiteLabel == SiteResultFilter;

    partial void OnSiteResultFilterChanged(string value)
    {
        CopyResultsView.Refresh();
        FileResultsView.Refresh();
    }

    // Lists the connected site and looks for the others straight away (once per connected site), so the picker is not just one row.
    private string _sitesSearchedFor = string.Empty;
    public void PrepareSitePicker()
    {
        if (IsDemoMode) { EnsureConnectedSiteListed(); return; }   // demo has no tenant to search
        EnsureConnectedSiteListed();
        var key = SourceUrl.Trim().TrimEnd('/');
        if (key.Length == 0 || key.Equals(_sitesSearchedFor, StringComparison.OrdinalIgnoreCase)) return;
        _sitesSearchedFor = key;
        _ = SearchSitesCommand.ExecuteAsync(null);
    }

    // Makes the connected source site the first, ticked entry of the picker (called when a source site is connected or the scope changes).
    // When the connected site is on another SharePoint host than the entries already listed (a different tenant was connected), those
    // entries are dropped, so sites of the old tenant are not offered (and ticked) for the new one.
    private void EnsureConnectedSiteListed()
    {
        if (string.IsNullOrWhiteSpace(SourceUrl)) return;
        var url = SourceUrl.Trim().TrimEnd('/');
        if (Uri.TryCreate(url, UriKind.Absolute, out var connectedUri))
            foreach (var other in AvailableSites.Where(s => !(Uri.TryCreate(s.Url, UriKind.Absolute, out var u) && u.Host.Equals(connectedUri.Host, StringComparison.OrdinalIgnoreCase))).ToList())
                AvailableSites.Remove(other);
        var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
        if (existing is { IsConnectedSource: true }) return;
        // The connected site changed: the old connected entry is an ordinary entry again (still listed, no longer forced on).
        foreach (var old in AvailableSites.Where(s => s.IsConnectedSource).ToList())
        {
            var index = AvailableSites.IndexOf(old);
            AvailableSites.RemoveAt(index);
            var demoted = new SiteChoice { Title = old.Title, Url = old.Url, IsChecked = false, StorageBytes = old.StorageBytes, SizeUnknown = old.SizeUnknown };
            demoted.PropertyChanged += OnSiteChoiceChanged;
            AvailableSites.Insert(index, demoted);
            if (demoted.StorageBytes == null && !demoted.SizeUnknown) QueueSiteSize(demoted);
        }
        if (existing != null) AvailableSites.Remove(existing);
        var connectedChoice = new SiteChoice { Title = existing?.Title ?? SitePair.ShortUrl(url), Url = url, IsChecked = true, IsConnectedSource = true,
                                               StorageBytes = existing?.StorageBytes, SizeUnknown = existing?.SizeUnknown ?? false };
        connectedChoice.PropertyChanged += OnSiteChoiceChanged;
        AvailableSites.Insert(0, connectedChoice);
        if (connectedChoice.StorageBytes == null) QueueSiteSize(connectedChoice);
        OnPropertyChanged(nameof(SelectedSiteCount)); OnPropertyChanged(nameof(SelectedSitesSizeText));
    }

    private CancellationTokenSource? _siteSearchCts;

    [RelayCommand]
    private async Task SearchSitesAsync()
    {
        if (!Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var src)) return;
        // A search still running for a previously connected site must not add its results to this one's list.
        _siteSearchCts?.Cancel();
        _siteSearchCts = new CancellationTokenSource();
        CancelSiteSizeReads();
        foreach (var known in AvailableSites.Where(c => c.StorageBytes == null && !c.SizeUnknown)) QueueSiteSize(known);   // re-queued under the new token
        var searchCt = _siteSearchCts.Token;
        IsSearchingSites = true;
        SitesStatus = Loc.T("VM_SitesSearching");
        try
        {
            var (found, problems) = await SpService.FindSitesAsync(src.Host, SourceSiteId, searchCt);
            searchCt.ThrowIfCancellationRequested();
            var known = AvailableSites.Select(s => s.Url).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var (title, url) in found)
            {
                if (known.Contains(url)) continue;
                var choice = new SiteChoice { Title = title, Url = url };
                choice.PropertyChanged += OnSiteChoiceChanged;
                QueueSiteSize(choice);
                AvailableSites.Add(choice);
            }
            // The connected site's real title, now that search found it.
            var connected = AvailableSites.FirstOrDefault(s => s.IsConnectedSource);
            var match = found.FirstOrDefault(f => connected != null && f.Url.Equals(connected.Url, StringComparison.OrdinalIgnoreCase));
            if (connected != null && match.Title != null) connected.Title = match.Title;
            SitesStatus = Loc.T("VM_SitesFound", found.Count) + (problems.Count > 0 ? " " + Loc.T("VM_SitesProblems", string.Join("; ", problems)) : "");
        }
        catch (OperationCanceledException) { SitesStatus = string.Empty; }
        catch (Exception ex) { SitesStatus = Loc.T("VM_SitesSearchFailed", ex.Message); }
        finally { if (!searchCt.IsCancellationRequested) IsSearchingSites = false; OnPropertyChanged(nameof(SelectedSiteCount)); OnPropertyChanged(nameof(SelectedSitesSizeText)); }
    }

    // Adds one site by its URL (also for a site that search cannot see). It must be on the same SharePoint host as the connected one.
    [RelayCommand]
    private async Task AddSiteByUrlAsync()
    {
        var url = NormalizeSiteUrl(SiteAddUrl).TrimEnd('/');
        if (url.Length == 0) return;
        if (ConnectionErrors.AdminCenterProblem(url) is { } adminProblem) { SitesStatus = adminProblem; return; }
        if (!Uri.TryCreate(url, UriKind.Absolute, out var added) || !Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var src) ||
            !added.Host.Equals(src.Host, StringComparison.OrdinalIgnoreCase))
        {
            SitesStatus = Loc.T("VM_SitesWrongHost");
            return;
        }
        IsAddingSite = true;
        try
        {
            await SpService.GetSiteIdAsync(url);   // fails with a clear message when the site is not there or not reachable
            var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
            if (existing != null) existing.IsChecked = true;
            else
            {
                var choice = new SiteChoice { Title = SitePair.ShortUrl(url), Url = url, IsChecked = true };
                choice.PropertyChanged += OnSiteChoiceChanged;
                QueueSiteSize(choice);
                AvailableSites.Add(choice);
            }
            SiteAddUrl = string.Empty;
            SitesStatus = string.Empty;
        }
        catch (Exception ex) { SitesStatus = ex.Message; }
        finally { IsAddingSite = false; OnPropertyChanged(nameof(SelectedSiteCount)); OnPropertyChanged(nameof(SelectedSitesSizeText)); }
    }

    // Target addresses read from an imported CSV, by source address: applied to a pair that has not been typed over by hand.
    private readonly Dictionary<string, string> _csvTargets = new(StringComparer.OrdinalIgnoreCase);

    // Reads "source,target" lines (header, comments, comma / semicolon / tab as for the people mapping): each source site on the connected
    // host is added to the list and ticked, and its target is filled in on the mapping step. The connected site itself keeps the target
    // that was connected, so a line for it is ignored.
    [RelayCommand]
    private void ImportSitePairs()
    {
        var dlg = new Microsoft.Win32.OpenFileDialog { Filter = Loc.T("Dlg_FilterCsv"), CheckFileExists = true };
        if (dlg.ShowDialog() != true) return;
        string text;
        try { text = System.IO.File.ReadAllText(dlg.FileName); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { SitesStatus = ex.Message; return; }

        int added = 0, skipped = 0;
        var connectedHost = Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var cu) ? cu.Host : string.Empty;
        foreach (var (source, target) in IdentityMapper.ParseCsvPairs(text))
        {
            var url = NormalizeSiteUrl(source).TrimEnd('/');
            if (ConnectionErrors.AdminCenterProblem(url) != null || (!string.IsNullOrWhiteSpace(target) && ConnectionErrors.AdminCenterProblem(NormalizeSiteUrl(target)) != null)) { skipped++; continue; }
            if (!Uri.TryCreate(url, UriKind.Absolute, out var su) || !su.Host.Equals(connectedHost, StringComparison.OrdinalIgnoreCase)) { skipped++; continue; }
            var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
            if (existing != null) existing.IsChecked = true;
            else
            {
                var choice = new SiteChoice { Title = SitePair.ShortUrl(url), Url = url, IsChecked = true };
                choice.PropertyChanged += OnSiteChoiceChanged;
                QueueSiteSize(choice);
                AvailableSites.Add(choice);
                added++;
            }
            if (!string.IsNullOrWhiteSpace(target)) _csvTargets[url] = NormalizeSiteUrl(target).TrimEnd('/');
        }
        OnPropertyChanged(nameof(SelectedSiteCount)); OnPropertyChanged(nameof(SelectedSitesSizeText));
        SitesStatus = Loc.T("VM_SitesImported", added, _csvTargets.Count, skipped);
    }

    // The format of the CSV that Import CSV reads, with an example built from the connected sites' own hosts.
    [RelayCommand]
    private void ShowSitesCsvHelp()
    {
        var (sourceHost, targetHost) = CsvExampleHosts();
        System.Windows.MessageBox.Show(Loc.T("Ui_SiteCsvHelpBody", sourceHost, targetHost), Loc.T("Ui_SiteCsvHelpTitle"),
            System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Information);
    }

    // Saves a starting file for Import CSV: the header, a comment line, and two example rows on the connected hosts.
    [RelayCommand]
    private void SaveSitePairsTemplate()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Dlg_FilterCsv"), FileName = "site-pairs-template.csv" };
        if (dlg.ShowDialog() != true) return;
        var (sourceHost, targetHost) = CsvExampleHosts();
        var rows = new[]
        {
            "# One line per site: the source address, then the target address (the target may be left empty). Lines starting with # are ignored.",
            $"{CsvReportExport.Field(sourceHost + "/sites/HR")},{CsvReportExport.Field(targetHost + "/sites/HR")}",
            $"{CsvReportExport.Field(sourceHost + "/sites/Finance")},{CsvReportExport.Field(targetHost + "/sites/Finance-New")}",
        };
        try { CsvReportExport.Save(dlg.FileName, "Source,Target", rows); SitesStatus = Loc.T("VM_SitesExported", dlg.FileName); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { SitesStatus = ex.Message; }
    }

    // https://host of the connected source and target sites, or a readable placeholder when one is not known yet.
    private (string Source, string Target) CsvExampleHosts()
    {
        static string HostOf(string url, string fallback) =>
            Uri.TryCreate((url ?? string.Empty).Trim(), UriKind.Absolute, out var u) ? $"{u.Scheme}://{u.Host}" : fallback;
        return (HostOf(SourceUrl, "https://source-tenant.sharepoint.com"), HostOf(TargetUrl, "https://target-tenant.sharepoint.com"));
    }

    // Writes the site list with its target addresses as "source,target" lines, to be edited and imported again (a repeatable migration).
    [RelayCommand]
    private void ExportSitePairs()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Dlg_FilterCsv"), FileName = "site-pairs.csv" };
        if (dlg.ShowDialog() != true) return;
        var rows = SitePairs.Count > 1
            ? SitePairs.Select(p => $"{CsvReportExport.Field(p.SourceUrl)},{CsvReportExport.Field(p.TargetUrl)}")
            : [$"{CsvReportExport.Field(SourceUrl.Trim())},{CsvReportExport.Field(TargetUrl.Trim())}"];
        try { CsvReportExport.Save(dlg.FileName, "Source,Target", rows); SitesStatus = Loc.T("VM_SitesExported", dlg.FileName); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { SitesStatus = ex.Message; }
    }

    [ObservableProperty] private bool _isAssessing;

    // The pre-migration assessment of the ticked sites (or just the connected one), saved as a CSV: size of every list and library, what is
    // over the 5,000-item threshold, versioning / approval / check-out settings the target must match, lists with their own permissions,
    // lookup and managed-metadata columns, and columns this app cannot recreate. Reads only.
    private CancellationTokenSource? _assessCts;

    [RelayCommand]
    private void CancelAssessment() => _assessCts?.Cancel();

    [RelayCommand]
    private async Task AssessSitesAsync()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Dlg_FilterCsv"), FileName = $"MigrationAssessment_{DateTime.Now:yyyyMMdd_HHmmss}.csv" };
        if (dlg.ShowDialog() != true) return;
        var sites = AvailableSites.Where(s => s.IsChecked || s.IsConnectedSource).Select(s => s.Url).DefaultIfEmpty(SourceUrl.Trim().TrimEnd('/')).ToList();
        IsAssessing = true;
        _assessCts = new CancellationTokenSource();
        try
        {
            var all = new List<AssessmentRow>();
            for (var i = 0; i < sites.Count; i++)
            {
                SitesStatus = Loc.T("VM_AssessingSite", i + 1, sites.Count, SitePair.ShortUrl(sites[i]));
                all.AddRange(await SpService.AssessSiteAsync(sites[i], _assessCts.Token));
            }
            static string YesNo(bool b) => b ? Loc.T("VM_Yes") : string.Empty;
            CsvReportExport.Save(dlg.FileName, Loc.T("VM_AssessmentHeader"), all.Select(r => string.Join(",",
                CsvReportExport.Field(r.Site), CsvReportExport.Field(r.List), CsvReportExport.Field(Loc.T(r.IsLibrary ? "VM_Library" : "VM_List")),
                r.Items, CsvReportExport.Field(YesNo(r.OverThreshold)), CsvReportExport.Field(YesNo(r.HasUniquePermissions)),
                CsvReportExport.Field(YesNo(r.Versioning)), CsvReportExport.Field(YesNo(r.MinorVersions)), CsvReportExport.Field(YesNo(r.ContentApproval)),
                CsvReportExport.Field(YesNo(r.RequireCheckout)), r.LookupColumns, r.ManagedMetadataColumns,
                CsvReportExport.Field(r.UnsupportedColumns), CsvReportExport.Field(r.Error))));
            var over = all.Count(r => r.OverThreshold);
            var unsup = all.Count(r => r.UnsupportedColumns.Length > 0);
            SitesStatus = Loc.T("VM_AssessmentDone", all.Count, over, unsup, dlg.FileName);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
        }
        catch (OperationCanceledException) when (_assessCts.IsCancellationRequested) { SitesStatus = Loc.T("VM_AssessmentCanceled"); }
        catch (Exception ex) { SitesStatus = Loc.T("VM_AssessmentFailed", ex.Message); }
        finally { IsAssessing = false; _assessCts.Dispose(); _assessCts = null; }
    }

    [RelayCommand]
    private void SelectAllSites()
    {
        foreach (var s in AvailableSites.Cast<SiteChoice>().Where(s => !s.IsUnreachable && (AvailableSitesView.Filter?.Invoke(s) ?? true))) s.IsChecked = true;
    }

    [RelayCommand]
    private void DeselectAllSites()
    {
        foreach (var s in AvailableSites.Where(s => !s.IsConnectedSource && (AvailableSitesView.Filter?.Invoke(s) ?? true))) s.IsChecked = false;
    }

    // Builds the pair list when the Target step is entered: the connected source site maps to the connected target; every other ticked
    // site maps to the same relative path on the target's host (editable). A pair that is still ticked is KEPT (with its resolved ids and
    // the target the user typed), so going Back and Next does not throw away a finished "Check targets".
    private void RebuildSitePairs()
    {
        var picked = AvailableSites.Where(s => s.IsChecked || s.IsConnectedSource).ToList();
        if (!IsSiteScope || picked.Count <= 1)
        {
            SitePairs.Clear();
            OnPropertyChanged(nameof(HasMultipleSites));
            return;
        }
        var connectedUrl = SourceUrl.Trim().TrimEnd('/');
        var old = SitePairs.ToDictionary(p => p.SourceUrl, StringComparer.OrdinalIgnoreCase);
        var next = new List<SitePair>();
        foreach (var s in picked.OrderByDescending(s => s.Url.Equals(connectedUrl, StringComparison.OrdinalIgnoreCase)))
        {
            var isConnected = s.Url.Equals(connectedUrl, StringComparison.OrdinalIgnoreCase);
            var isNew = !old.TryGetValue(s.Url, out var pair);
            if (isNew)
            {
                pair = new SitePair { SourceUrl = s.Url };
                pair.PropertyChanged += (sender, e) =>
                {
                    if (e.PropertyName == nameof(SitePair.TargetUrl) && sender is SitePair edited)
                    {
                        edited.TargetResolved = false;
                        edited.TargetProblem = string.Empty;
                        OnPropertyChanged(nameof(SharedTargetsText));
                        if (!_settingPairTarget) edited.IsTargetEdited = true;
                    }
                    if (e.PropertyName == nameof(SitePair.TargetResolved)) NextCommand.NotifyCanExecuteChanged();
                };
            }
            pair!.Selection = SelectionFor(s);
            pair.SourceTitle = s.Title;
            pair.IsConnectedPair = isConnected;
            _settingPairTarget = true;
            try
            {
                if (isConnected) { if ((isNew || !pair.IsTargetEdited) && !pair.TargetUrl.Equals(TargetUrl.Trim().TrimEnd('/'), StringComparison.OrdinalIgnoreCase)) pair.TargetUrl = TargetUrl.Trim().TrimEnd('/'); }
                else if (isNew || (!pair.IsTargetEdited && string.IsNullOrWhiteSpace(pair.TargetUrl))) pair.TargetUrl = SuggestTargetUrl(s.Url);
                if (!isConnected && (isNew || !pair.IsTargetEdited) && _csvTargets.TryGetValue(s.Url, out var fromCsv))
                {
                    pair.TargetUrl = fromCsv;
                    pair.IsTargetEdited = true;   // typed in a file: a later suggestion must not replace it
                }
            }
            finally { _settingPairTarget = false; }
            next.Add(pair);
        }
        // Two sites with the same title get their address appended, so a row, a filter entry or a summary never means both.
        foreach (var group in next.GroupBy(p => p.TitleOnly, StringComparer.CurrentCultureIgnoreCase))
        {
            var dup = group.Count() > 1;
            foreach (var p in group) p.LabelOverride = dup ? $"{p.TitleOnly} ({SitePair.ShortUrl(p.SourceUrl)})" : string.Empty;
        }
        SitePairs.Clear();
        foreach (var p in next) SitePairs.Add(p);
        OnPropertyChanged(nameof(HasMultipleSites));
        OnPropertyChanged(nameof(SharedTargetsText));
        NextCommand.NotifyCanExecuteChanged();
        AutoCheckSitePairs();
    }

    // Checks the targets as soon as there is a connected target and a pair that is not checked yet, so the user is not left wondering why
    // Next is disabled behind a button.
    private void AutoCheckSitePairs()
    {
        if (!TargetConnected || IsCheckingSitePairs || SitePairs.Count < 2 || SitePairs.All(p => p.TargetResolved)) return;
        _ = CheckSitePairsCommand.ExecuteAsync(null);
    }

    // True while the code (not the user) sets a pair's target, so it is not mistaken for a user edit.
    private bool _settingPairTarget;

    // A target was (re)connected: the connected pair now maps to it, and rows the user has not edited are suggested again from the new
    // target's host. Without this the rows kept the previous session's (or an empty) target while the banner showed the new one.
    partial void OnTargetConnectedChanged(bool value)
    {
        if (!value || SitePairs.Count == 0) return;
        _settingPairTarget = true;
        try
        {
            foreach (var pair in SitePairs)
            {
                if (pair.IsConnectedPair) { pair.TargetUrl = TargetUrl.Trim().TrimEnd('/'); pair.IsTargetEdited = false; }   // a newly connected target replaces a typed one
                else if (!pair.IsTargetEdited) pair.TargetUrl = SuggestTargetUrl(pair.SourceUrl);
            }
        }
        finally { _settingPairTarget = false; }
        NextCommand.NotifyCanExecuteChanged();
        AutoCheckSitePairs();
    }

    // Same relative path on the target's host. With no target connected yet there is nothing to suggest.
    private string SuggestTargetUrl(string sourceUrl)
    {
        if (!Uri.TryCreate(TargetUrl.Trim(), UriKind.Absolute, out var tgt) || !Uri.TryCreate(sourceUrl, UriKind.Absolute, out var src))
            return string.Empty;
        return $"{tgt.Scheme}://{tgt.Host}{src.AbsolutePath.TrimEnd('/')}";
    }

    // Selections from a saved job, for sites whose tree has not been opened this session.
    private readonly Dictionary<string, ContentSelection> _restoredSelections = new(StringComparer.OrdinalIgnoreCase);

    // What to copy of this site: what is ticked in its tree if the tree was opened, else the selection saved with a job, else everything.
    private ContentSelection? SelectionFor(SiteChoice choice) =>
        choice.ContentLoaded ? choice.BuildSelection() : _restoredSelections.TryGetValue(choice.Url.TrimEnd('/'), out var saved) ? saved : null;

    // A site that is ticked but has nothing chosen in its tree would copy none of its libraries and lists.
    private bool SiteWithNothingChosen() => AvailableSites.Any(site => (site.IsChecked || site.IsConnectedSource) && site.ContentLoaded && site.NothingSelected);

    // The "Select all" / "Deselect all" links of one site's tree.
    public void SetSiteContentChecked(SiteChoice choice, bool value)
    {
        foreach (var node in choice.Libraries) node.SetCheckedDeep(value);
        NotifySelectionChanged();
    }

    // Opens the "Choose what to copy" tree of one site: its libraries, all ticked (= the whole site) until the user narrows them.
    public async Task LoadSiteContentAsync(SiteChoice choice)
    {
        if (choice.ContentLoaded || choice.IsLoadingContent) return;
        choice.IsLoadingContent = true;
        choice.ContentError = string.Empty;
        try
        {
            var siteId = choice.IsConnectedSource && !string.IsNullOrEmpty(SourceSiteId) ? SourceSiteId : await SpService.GetSiteIdAsync(choice.Url.TrimEnd('/'));
            var libs = await SpService.GetLibrariesAsync(siteId, choice.Url.TrimEnd('/'));
            var customLists = await SpService.GetCustomListsAsync(choice.Url.TrimEnd('/'));
            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                choice.Libraries.Clear();
                foreach (var lib in libs) { lib.IsChecked = true; choice.Libraries.Add(lib); }
                foreach (var (id, title, baseTemplate) in customLists)
                    choice.Libraries.Add(new SharePointNode
                    {
                        Id = id, Name = title, DriveId = string.Empty, SiteId = siteId, SiteUrl = choice.Url.TrimEnd('/'), Type = NodeType.Library,
                        HasChildren = false, IsCustomList = true, ListBaseTemplate = baseTemplate, IsChecked = true,
                    });
                choice.ContentLoaded = true;
            });
            _restoredSelections.Remove(choice.Url.TrimEnd('/'));   // the user takes over from a saved selection
        }
        catch (Exception ex) { choice.ContentError = Loc.T("Sel_LoadFailed", choice.Url, ex.Message.TrimEnd('.', ' ')); }
        finally { choice.IsLoadingContent = false; }
    }

    // Resolves every pair's source and target site (an unresolvable target turns the row red and keeps Next disabled).
    [RelayCommand]
    private async Task CheckSitePairsAsync()
    {
        IsCheckingSitePairs = true;
        try
        {
            foreach (var pair in SitePairs)
            {
                pair.TargetProblem = string.Empty;
                pair.CanCreateTarget = false;
                var lookingUpTarget = false;
                try
                {
                    pair.SourceSiteId = await SpService.GetSiteIdAsync(pair.SourceUrl);
                    var tgt = NormalizeSiteUrl(pair.TargetUrl).TrimEnd('/');
                    if (tgt.Length == 0) throw new InvalidOperationException(Loc.T("VM_SiteTargetMissing"));
                    if (tgt.Equals(pair.SourceUrl, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException(Loc.T("VM_SiteTargetSameAsSource"));
                    if (IsMultiTenant && Uri.TryCreate(tgt, UriKind.Absolute, out var t) && Uri.TryCreate(pair.SourceUrl, UriKind.Absolute, out var s) &&
                        t.Host.Equals(s.Host, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException(Loc.T("VM_SameTenantError"));
                    if (!string.Equals(pair.TargetUrl, tgt, StringComparison.Ordinal))
                    {
                        _settingPairTarget = true;
                        try { pair.TargetUrl = tgt; }   // the normalized form; not a user edit
                        finally { _settingPairTarget = false; }
                    }
                    // Routing is by SharePoint host: make sure each target's host uses the target sign-in (multi-tenant).
                    if (IsMultiTenant) Router.RegisterHost(tgt, TargetAuthService);
                    lookingUpTarget = true;
                    var resolvedId = await SpService.GetSiteIdAsync(tgt);
                    // The target box may have been edited while this lookup ran: that id belongs to the old address, so do not approve it.
                    if (!string.Equals(NormalizeSiteUrl(pair.TargetUrl).TrimEnd('/'), tgt, StringComparison.OrdinalIgnoreCase)) continue;
                    pair.TargetSiteId = resolvedId;
                    pair.TargetResolved = true;
                }
                catch (Exception ex)
                {
                    pair.TargetResolved = false;
                    pair.TargetProblem = ex.Message;
                    // A target that is simply not there can be created from the source.
                    pair.CanCreateTarget = lookingUpTarget && (ex is Microsoft.Graph.Models.ODataErrors.ODataError { ResponseStatusCode: 404 }
                        || ex.Message.Contains(Loc.T("Svc_Sp_CouldNotFindSite", string.Empty).Trim(), StringComparison.OrdinalIgnoreCase));
                }
            }
        }
        finally { IsCheckingSitePairs = false; NextCommand.NotifyCanExecuteChanged(); }
    }

    // "Create" on a row whose target does not exist: makes the site from the source's title, kind, language and description, then checks again.
    [RelayCommand]
    private async Task CreateSitePairTargetAsync(SitePair? pair)
    {
        if (pair == null || pair.IsCreatingTarget) return;
        pair.IsCreatingTarget = true;
        pair.TargetProblem = string.Empty;
        try
        {
            var prov = new SiteProvisioningService(SpService);
            var info = await prov.ReadSourceAsync(pair.SourceUrl, CancellationToken.None);
            var progress = new Progress<string>(m => pair.TargetProblem = m);
            var result = await prov.CreateAsync(info, NormalizeSiteUrl(pair.TargetUrl).TrimEnd('/'), progress, CancellationToken.None);
            if (!result.Created) { pair.TargetProblem = Loc.T("Prov_CreateFailed", result.Problem ?? string.Empty); return; }
            if (!string.IsNullOrEmpty(result.Url) && !string.Equals(result.Url.TrimEnd('/'), pair.TargetUrl.TrimEnd('/'), StringComparison.OrdinalIgnoreCase))
            {
                _settingPairTarget = true;
                try { pair.TargetUrl = result.Url.TrimEnd('/'); }
                finally { _settingPairTarget = false; }
            }
            pair.CanCreateTarget = false;
        }
        catch (Exception ex) { pair.TargetProblem = Loc.T("Prov_CreateFailed", ex.Message); return; }
        finally { pair.IsCreatingTarget = false; }
        await CheckSitePairsAsync();
    }

    // Allowed, but seldom meant: libraries and lists of the same name end up in one. Empty when every site has a target of its own.
    public string SharedTargetsText => string.Join("\n", SitePairs.Count < 2 ? [] : SitePairs
        .Where(p => !string.IsNullOrWhiteSpace(p.TargetUrl))
        .GroupBy(p => p.TargetUrl.Trim().TrimEnd('/'), StringComparer.OrdinalIgnoreCase)
        .Where(g => g.Count() > 1)
        .Select(g => Loc.T("VM_SharedTarget", string.Join(", ", g.Select(p => p.Label)), SitePair.ShortUrl(g.Key))));

    // Every mapped target must be resolved before a multi-site run can start.
    // True once every picked site has a confirmed target (drives which button on the target table is the highlighted one).
    public bool SitePairsChecked => SitePairs.Count > 0 && SitePairs.All(p => p.TargetResolved);

    private bool SitePairsReady() => !HasMultipleSites || (SitePairs.Count > 0 && SitePairs.All(p => p.TargetResolved));

    // A short per-site result line shown when a pair has finished.
    private string SummarizePair(SitePair pair)
    {
        var rows = CopyResults.Where(r => r.SiteLabel == pair.Label && !r.IsPermissionResult).ToList();
        int ok = rows.Count(r => r.Status == CopyStatus.Success), failed = rows.Count(r => r.Status == CopyStatus.Failed),
            skipped = rows.Count(r => r.Status == CopyStatus.Skipped);
        return Loc.T("VM_SiteSummary", ok, failed, skipped);
    }
}
