using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows.Data;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.ViewModels;

// A site offered in the Site-scope picker (found by search, or added by its URL).
public partial class SiteChoice : ObservableObject
{
    [ObservableProperty] private string _title = string.Empty;
    [ObservableProperty] private string _url = string.Empty;
    [ObservableProperty] private bool _isChecked;
    // The site the user connected on the first step: always part of the run, so it cannot be unticked.
    public bool IsConnectedSource { get; init; }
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
    [ObservableProperty] private bool _isCheckingSitePairs;

    partial void OnSiteFilterChanged(string value) => AvailableSitesView.Refresh();

    public int SelectedSiteCount => AvailableSites.Count(s => s.IsChecked || s.IsConnectedSource);

    // The multi-site mapping is shown on the Target step only when more than the connected site is picked.
    public bool HasMultipleSites => IsSiteScope && SitePairs.Count > 1;

    // True while and after a multi-site run: the results show a Site filter and per-site status.
    public bool IsMultiSiteRun => _runSitePairs.Count > 1;
    public ObservableCollection<string> SiteFilterOptions { get; } = [];
    [ObservableProperty] private string _siteResultFilter = string.Empty;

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
        EnsureConnectedSiteListed();
        var key = SourceUrl.Trim().TrimEnd('/');
        if (key.Length == 0 || key.Equals(_sitesSearchedFor, StringComparison.OrdinalIgnoreCase)) return;
        _sitesSearchedFor = key;
        _ = SearchSitesCommand.ExecuteAsync(null);
    }

    // Makes the connected source site the first, ticked entry of the picker (called when a source site is connected or the scope changes).
    private void EnsureConnectedSiteListed()
    {
        if (string.IsNullOrWhiteSpace(SourceUrl)) return;
        var url = SourceUrl.Trim().TrimEnd('/');
        var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
        if (existing is { IsConnectedSource: true }) return;
        // The connected site changed: drop the old connected entry and anything found for another host.
        foreach (var old in AvailableSites.Where(s => s.IsConnectedSource).ToList()) AvailableSites.Remove(old);
        if (existing != null) AvailableSites.Remove(existing);
        AvailableSites.Insert(0, new SiteChoice { Title = SitePair.ShortUrl(url), Url = url, IsChecked = true, IsConnectedSource = true });
        OnPropertyChanged(nameof(SelectedSiteCount));
    }

    [RelayCommand]
    private async Task SearchSitesAsync()
    {
        if (!Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var src)) return;
        IsSearchingSites = true;
        SitesStatus = Loc.T("VM_SitesSearching");
        try
        {
            var (found, problems) = await SpService.FindSitesAsync(src.Host, SourceSiteId);
            var known = AvailableSites.Select(s => s.Url).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var (title, url) in found)
            {
                if (known.Contains(url)) continue;
                var choice = new SiteChoice { Title = title, Url = url };
                choice.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(SiteChoice.IsChecked)) OnPropertyChanged(nameof(SelectedSiteCount)); };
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
        finally { IsSearchingSites = false; OnPropertyChanged(nameof(SelectedSiteCount)); }
    }

    // Adds one site by its URL (also for a site that search cannot see). It must be on the same SharePoint host as the connected one.
    [RelayCommand]
    private async Task AddSiteByUrlAsync()
    {
        var url = NormalizeSiteUrl(SiteAddUrl).TrimEnd('/');
        if (url.Length == 0) return;
        if (!Uri.TryCreate(url, UriKind.Absolute, out var added) || !Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var src) ||
            !added.Host.Equals(src.Host, StringComparison.OrdinalIgnoreCase))
        {
            SitesStatus = Loc.T("VM_SitesWrongHost");
            return;
        }
        IsSearchingSites = true;
        try
        {
            await SpService.GetSiteIdAsync(url);   // fails with a clear message when the site is not there or not reachable
            var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
            if (existing != null) existing.IsChecked = true;
            else
            {
                var choice = new SiteChoice { Title = SitePair.ShortUrl(url), Url = url, IsChecked = true };
                choice.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(SiteChoice.IsChecked)) OnPropertyChanged(nameof(SelectedSiteCount)); };
                AvailableSites.Add(choice);
            }
            SiteAddUrl = string.Empty;
            SitesStatus = string.Empty;
        }
        catch (Exception ex) { SitesStatus = ex.Message; }
        finally { IsSearchingSites = false; OnPropertyChanged(nameof(SelectedSiteCount)); }
    }

    [RelayCommand]
    private void SelectAllSites()
    {
        foreach (var s in AvailableSites.Cast<SiteChoice>().Where(s => AvailableSitesView.Filter?.Invoke(s) ?? true)) s.IsChecked = true;
    }

    [RelayCommand]
    private void DeselectAllSites()
    {
        foreach (var s in AvailableSites.Where(s => !s.IsConnectedSource)) s.IsChecked = false;
    }

    // Builds the pair list when the Target step is entered: the connected source site maps to the connected target; every other ticked
    // site maps to the same relative path on the target's host (editable). Existing target edits are kept for sites still ticked.
    private void RebuildSitePairs()
    {
        // Only targets the user typed are kept across a rebuild; the rest are suggested again from the (possibly new) target site.
        var oldTargets = SitePairs.Where(p => p.IsTargetEdited).ToDictionary(p => p.SourceUrl, p => p.TargetUrl, StringComparer.OrdinalIgnoreCase);
        var picked = AvailableSites.Where(s => s.IsChecked || s.IsConnectedSource).ToList();
        SitePairs.Clear();
        if (!IsSiteScope || picked.Count <= 1)
        {
            OnPropertyChanged(nameof(HasMultipleSites));
            return;
        }
        var connectedUrl = SourceUrl.Trim().TrimEnd('/');
        foreach (var s in picked.OrderByDescending(s => s.Url.Equals(connectedUrl, StringComparison.OrdinalIgnoreCase)))
        {
            var isConnected = s.Url.Equals(connectedUrl, StringComparison.OrdinalIgnoreCase);
            var pair = new SitePair { SourceUrl = s.Url, SourceTitle = s.Title, IsConnectedPair = isConnected };
            _settingPairTarget = true;
            try
            {
                if (isConnected) pair.TargetUrl = TargetUrl.Trim().TrimEnd('/');
                else if (oldTargets.TryGetValue(s.Url, out var kept) && !string.IsNullOrWhiteSpace(kept)) { pair.TargetUrl = kept; pair.IsTargetEdited = true; }
                else pair.TargetUrl = SuggestTargetUrl(s.Url);
            }
            finally { _settingPairTarget = false; }
            pair.PropertyChanged += (sender, e) =>
            {
                if (e.PropertyName == nameof(SitePair.TargetUrl) && sender is SitePair edited)
                {
                    edited.TargetResolved = false;
                    edited.TargetProblem = string.Empty;
                    if (!_settingPairTarget && !edited.IsConnectedPair) edited.IsTargetEdited = true;
                }
                if (e.PropertyName == nameof(SitePair.TargetResolved)) NextCommand.NotifyCanExecuteChanged();
            };
            SitePairs.Add(pair);
        }
        OnPropertyChanged(nameof(HasMultipleSites));
        NextCommand.NotifyCanExecuteChanged();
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
                if (pair.IsConnectedPair) pair.TargetUrl = TargetUrl.Trim().TrimEnd('/');
                else if (!pair.IsTargetEdited) pair.TargetUrl = SuggestTargetUrl(pair.SourceUrl);
            }
        }
        finally { _settingPairTarget = false; }
        NextCommand.NotifyCanExecuteChanged();
    }

    // Same relative path on the target's host. With no target connected yet there is nothing to suggest.
    private string SuggestTargetUrl(string sourceUrl)
    {
        if (!Uri.TryCreate(TargetUrl.Trim(), UriKind.Absolute, out var tgt) || !Uri.TryCreate(sourceUrl, UriKind.Absolute, out var src))
            return string.Empty;
        return $"{tgt.Scheme}://{tgt.Host}{src.AbsolutePath.TrimEnd('/')}";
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
                }
            }
        }
        finally { IsCheckingSitePairs = false; NextCommand.NotifyCanExecuteChanged(); }
    }

    // Every mapped target must be resolved before a multi-site run can start.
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
