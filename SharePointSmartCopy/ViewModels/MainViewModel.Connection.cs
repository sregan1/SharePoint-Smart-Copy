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

// Partial class MainViewModel: Connection. The shared fields, constructor and core setup live in MainViewModel.cs.
public partial class MainViewModel : ObservableObject
{
    // ── Step 0: Source ────────────────────────────────────────────────────────

    [ObservableProperty] private string _sourceUrl = string.Empty;
    [ObservableProperty] private string _sourceStatus = string.Empty;
    [ObservableProperty] [NotifyCanExecuteChangedFor(nameof(NextCommand))] private bool _sourceConnected;
    [ObservableProperty] private string _sourceSiteId = string.Empty;
    [ObservableProperty] [NotifyPropertyChangedFor(nameof(HeaderAccountsText))]
    private string _signedInUser = string.Empty;
    [ObservableProperty] private bool _isConnectingSource;

    // The tenant (the SharePoint host name without ".sharepoint.com" and without OneDrive's "-my") the single-tenant sign-in was
    // made for; empty before the first sign-in.
    private string _signedInTenant = string.Empty;

    internal static string TenantOf(string url)
    {
        if (!Uri.TryCreate(url?.Trim(), UriKind.Absolute, out var u)) return string.Empty;
        var label = u.Host.Split('.')[0];
        return (label.EndsWith("-my", StringComparison.OrdinalIgnoreCase) ? label[..^3] : label).ToLowerInvariant();
    }

    // SharePoint Online only answers over https. A site typed as http:// let the Graph calls work but failed every SharePoint
    // REST and Migration API call (AADSTS500011), leaving a half-finished copy. The address is corrected when Connect is
    // pressed (not while typing, which would move the cursor), and the corrected text shows in the box.
    private static string NormalizeSiteUrl(string url)
    {
        var trimmed = url?.Trim() ?? string.Empty;
        return trimmed.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ? "https://" + trimmed["http://".Length..] : trimmed;
    }

    [RelayCommand]
    private async Task ConnectSourceAsync()
    {
        _connectSourceCts?.Cancel();
        _connectSourceCts = new CancellationTokenSource();
        var ct = _connectSourceCts.Token;
        SourceUrl = NormalizeSiteUrl(SourceUrl);
        _missingJobParts.Clear();   // they belong to the saved job that was opened last

        SourceStatus       = Loc.T("VM_Connecting");
        ConnectionNotice   = string.Empty;
        SourceConnected    = false;
        IsBusy             = true;
        IsConnectingSource = true;
        try
        {
            if (ConnectionErrors.AdminCenterProblem(SourceUrl) is { } sourceProblem) throw new ConnectionErrors.NotASiteAddressException(sourceProblem);
            // Single tenant: one sign-in serves every site, and it stays valid until the app is reconfigured. A URL on a DIFFERENT
            // tenant than the one signed in to used to silently reuse that sign-in (no prompt), so "switching to tenant B"
            // kept using tenant A. A change of tenant now clears the sign-in and asks again.
            var urlTenant = TenantOf(SourceUrl);
            if (!IsMultiTenant && AuthService.IsAuthenticated && _signedInTenant.Length > 0 && urlTenant.Length > 0 &&
                !urlTenant.Equals(_signedInTenant, StringComparison.OrdinalIgnoreCase))
            {
                await AuthService.SignOutAsync();
                _signedInTenant = string.Empty;
            }
            await AuthService.SignInForTenantAsync(urlTenant, ct);
            ct.ThrowIfCancellationRequested();
            if (!IsMultiTenant) _signedInTenant = urlTenant;
            SignedInUser = AuthService.UserName ?? string.Empty;
            if (IsMultiTenant)
            {
                // Mirror of the check in ConnectTargetAsync: routing is by host, so registering the
                // source on the target's host would silently re-route the target to the source sign-in.
                if (TargetConnected && Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var srcUri)
                    && Uri.TryCreate(TargetUrl.Trim(), UriKind.Absolute, out var tgtUri)
                    && srcUri.Host.Equals(tgtUri.Host, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException(Loc.T("VM_SameTenantError"));
                Router.RegisterHost(SourceUrl.Trim(), AuthService);
            }
            SourceSiteId = await SpService.GetSiteIdAsync(SourceUrl.Trim());
            await AuthService.RememberAccountForTenantAsync(urlTenant);
            ct.ThrowIfCancellationRequested();
            SourceStatus    = Loc.T("VM_SourceConnectedAs", SignedInUser);
            SourceConnected = true;
            if (IsSiteScope) PrepareSitePicker(); else EnsureConnectedSiteListed();
            Settings.SourceUrl = SourceUrl.Trim();
            Settings.Save();
            CurrentStep = 1;
            _librariesLoad = LoadLibrariesAsync();
            _ = RefreshToolAccessAsync();
        }
        catch (OperationCanceledException) { SourceStatus = string.Empty; }
        catch (Exception ex)              { SetSourceError(ex); }
        finally
        {
            IsBusy             = false;
            IsConnectingSource = false;
        }
    }

    [RelayCommand]
    private void CancelConnectSource()
    {
        _connectSourceCts?.Cancel();
        IsConnectingSource = false;
        SourceStatus       = string.Empty;
        IsBusy             = false;
    }

    // The Disconnect button on the first screen: also signs out, so the next Connect asks for a fresh sign-in instead of
    // silently reusing the remembered account. (DisconnectSource itself is also called internally, without signing out.)
    [RelayCommand]
    private async Task SignOutAndDisconnectSourceAsync()
    {
        _connectSourceCts?.Cancel();
        try { await AuthService.SignOutAsync(); } catch { /* a failed sign-out still disconnects */ }
        _signedInTenant = string.Empty;
        SignedInUser    = string.Empty;
        DisconnectSource();
        // Single tenant: the target shares this sign-in, which is now gone.
        if (ReferenceEquals(TargetAuthService, AuthService)) DisconnectTarget();
    }

    [RelayCommand]
    private void DisconnectSource()
    {
        SourceConnected = false;
        SourceStatus    = string.Empty;
        SourceSiteId    = string.Empty;
    }

    // ── Step 1: Browse ────────────────────────────────────────────────────────

    [ObservableProperty] private ObservableCollection<SharePointNode> _sourceLibraries = [];

    // The read of the source's libraries and lists that a connection started, and what went wrong with the last one (null = nothing).
    private Task? _librariesLoad;
    private string? LibrariesLoadProblem { get; set; }

    public async Task LoadLibrariesAsync()
    {
        IsBusy = true;
        StatusMessage = Loc.T("VM_LoadingLibraries");
        string? problem = null;   // shown at the end: set earlier, it was cleared again before anyone could read it
        try
        {
            var libs = await SpService.GetLibrariesAsync(SourceSiteId, SourceUrl.Trim());

            List<(string Id, string Title, int BaseTemplate)> customLists = [];
            // Library scope picks lists in the tree; Site scope copies every list, so they are loaded too (the Options
            // step lists them, counts them, and decides from them whether the list item version option applies).
            if (CopyScope is CopyScope.Library or CopyScope.Site)
            {
                try { customLists = await SpService.GetCustomListsAsync(SourceUrl.TrimEnd('/')); }
                catch (Exception ex) { problem = Loc.T("VM_ListCopyWarning", ex.Message); }   // the libraries are still shown
            }

            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                SourceLibraries.Clear();
                foreach (var lib in libs)
                {
                    // Library scope: selecting whole libraries — prevent confusing child expansion
                    if (CopyScope == CopyScope.Library)
                    {
                        lib.HasChildren = false;
                        lib.Children.Clear();
                    }
                    SourceLibraries.Add(lib);
                }
                foreach (var (id, title, baseTemplate) in customLists)
                {
                    var listNode = new SharePointNode
                    {
                        Id               = id,
                        Name             = title,
                        DriveId          = string.Empty,
                        SiteId           = SourceSiteId,
                        SiteUrl          = SourceUrl,
                        Type             = NodeType.Library,
                        HasChildren      = CopyScope == CopyScope.Library,
                        IsCustomList     = true,
                        ListBaseTemplate = baseTemplate,
                    };
                    // Site scope has no source tree to expand, so no lazy-load placeholder.
                    if (CopyScope == CopyScope.Library)
                        listNode.Children.Add(new SharePointNode { Name = "__placeholder__", Id = "ph" });
                    SourceLibraries.Add(listNode);
                }
            });
        }
        catch (Exception ex)
        {
            problem = Loc.T("VM_ErrorLoadingLibraries", ex.Message);
        }
        finally
        {
            IsBusy = false;
            StatusMessage = problem ?? string.Empty;
            LibrariesLoadProblem = problem;
        }
    }

    // Loads the Site Pages library and immediately expands it to show page files.
    public async Task LoadPageLibraryAsync()
    {
        IsBusy = true;
        StatusMessage = Loc.T("VM_LoadingSitePages");
        string? errorMessage = null;
        try
        {
            var sitePagesNode = await SpService.GetSitePagesLibraryAsync(SourceSiteId, SourceUrl.Trim());
            if (sitePagesNode == null)
            {
                errorMessage = Loc.T("VM_NoSitePagesLibrary");
                return;
            }

            // Pre-load the pages so the user sees them immediately without expanding
            var pages = await SpService.GetChildrenAsync(
                sitePagesNode.DriveId, sitePagesNode.Id,
                sitePagesNode.SiteId, sitePagesNode.SiteUrl);

            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                SourceLibraries.Clear();
                sitePagesNode.Children.Clear();
                sitePagesNode.IsExpanded = true;
                foreach (var page in pages)
                {
                    page.Parent = sitePagesNode;
                    page.IsPage = true;
                    sitePagesNode.Children.Add(page);
                }
                sitePagesNode.HasChildren = sitePagesNode.Children.Count > 0;
                SourceLibraries.Add(sitePagesNode);
            });
        }
        catch (Exception ex)
        {
            errorMessage = Loc.T("VM_ErrorLoadingSitePages", ex.Message);
        }
        finally
        {
            IsBusy = false;
            StatusMessage = errorMessage ?? string.Empty;
        }
    }

    public async Task LoadNodeChildrenAsync(SharePointNode node)
    {
        if (!node.HasChildren) return;
        if (!node.Children.Any(c => c.IsPlaceholder)) return;

        node.IsLoading = true;
        try
        {
            if (node.IsCustomList)
            {
                var items = await SpService.GetListItemTitlesAsync(SourceUrl.TrimEnd('/'), node.Id);
                System.Windows.Application.Current.Dispatcher.Invoke(() =>
                {
                    node.Children.Clear();
                    foreach (var (id, title, _) in items)
                        node.Children.Add(new SharePointNode
                        {
                            Name         = string.IsNullOrWhiteSpace(title) ? Loc.T("VM_ItemNumber", id) : title,
                            Id           = id,
                            Type         = NodeType.ListItem,
                            SourceListId = node.Id,
                            SiteId       = node.SiteId,
                            SiteUrl      = node.SiteUrl,
                            HasChildren  = false,
                            IsChecked    = node.IsChecked == true,
                            Parent       = node,
                        });
                    if (!node.Children.Any())
                        node.HasChildren = false;
                });
                return;
            }

            var children = await SpService.GetChildrenAsync(node.DriveId, node.Id, node.SiteId, node.SiteUrl);
            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                node.Children.Clear();
                foreach (var child in children)
                {
                    child.Parent = node;
                    // A folder that is already ticked ("Select all", or ticked before it was opened) shows everything inside it as ticked:
                    // its children are only loaded now, so the tick must be handed down here.
                    if (node.IsChecked == true) child.IsChecked = true;
                    node.Children.Add(child);
                }
                if (!node.Children.Any())
                    node.HasChildren = false;
            });
        }
        catch (Exception ex)
        {
            System.Windows.Application.Current.Dispatcher.Invoke(() => node.Children.Clear());
            StatusMessage = Loc.T("VM_ErrorLoadingFolder", ex.Message);
        }
        finally { node.IsLoading = false; }
    }

    public void SelectAllSource(bool value)
    {
        foreach (var lib in SourceLibraries)
            lib.SetCheckedDeep(value);
    }

    // Expand all: opens every folder, loading each level on the way, down to this many levels below a library (a big library would
    // otherwise mean thousands of calls). Deeper folders open when you click them.
    private const int ExpandAllDepth = 3;

    public async Task ExpandAllSourceAsync()
    {
        async Task Open(SharePointNode node, int depth)
        {
            if (node.Type == NodeType.File || node.IsPlaceholder || node.IsCustomList || !node.HasChildren) return;
            await LoadNodeChildrenAsync(node);
            node.IsExpanded = true;
            if (depth >= ExpandAllDepth) return;
            foreach (var child in node.Children.ToList()) await Open(child, depth + 1);
        }
        foreach (var lib in SourceLibraries.ToList()) await Open(lib, 1);
    }

    public void CollapseAllSource()
    {
        void Close(SharePointNode node)
        {
            foreach (var c in node.Children) Close(c);
            node.IsExpanded = false;
        }
        foreach (var lib in SourceLibraries) Close(lib);
    }

    public int SelectedSourceCount
    {
        get
        {
            int count = 0;
            foreach (var lib in SourceLibraries)
                count += lib.GetCheckedNodes().Count();
            return count;
        }
    }

    // ── Step 2: Target ────────────────────────────────────────────────────────

    [ObservableProperty] private string _targetUrl = string.Empty;
    [ObservableProperty] private string _targetStatus = string.Empty;
    [ObservableProperty] [NotifyCanExecuteChangedFor(nameof(NextCommand))] private bool _targetConnected;
    [ObservableProperty] private string _targetSiteId = string.Empty;
    [ObservableProperty] private ObservableCollection<SharePointNode> _targetLibraries = [];
    [ObservableProperty] [NotifyCanExecuteChangedFor(nameof(NextCommand))] private SharePointNode? _selectedTargetFolder;
    [ObservableProperty] private ObservableCollection<ListPickerItem> _targetCustomLists = [];

    // Item-level copies: one destination per source list (the nodes carry their own choice).
    // Rebuilt whenever the Target step is entered and after the target's lists load.
    public ObservableCollection<SharePointNode> ItemDestinationNodes { get; } = [];

    private static bool IsItemLevelList(SharePointNode l) =>
        l.IsCustomList && (l.IsChecked == null || l.Children.Any(c => c.Type == NodeType.ListItem && c.IsChecked == true));

    private void RebuildItemDestinations()
    {
        foreach (var n in ItemDestinationNodes) n.PropertyChanged -= OnItemDestinationChanged;
        ItemDestinationNodes.Clear();
        if (CopyScope == CopyScope.Library)
            foreach (var n in SourceLibraries.Where(IsItemLevelList))
            {
                n.PropertyChanged += OnItemDestinationChanged;
                ItemDestinationNodes.Add(n);
                ApplyDefaultDestination(n);
            }
        NextCommand.NotifyCanExecuteChanged();
    }

    // Default: the target list with the same name if there is one, otherwise "create new" named after
    // the source list. Always visible and editable per list on the Target step.
    private void ApplyDefaultDestination(SharePointNode n)
    {
        if (n.DestinationList != null || TargetCustomLists.Count == 0) return;
        n.DestinationList = TargetCustomLists.FirstOrDefault(l =>
                l.Id != SharePointNode.NewDestinationSentinelId &&
                string.Equals(l.Title, n.Name, StringComparison.OrdinalIgnoreCase))
            ?? TargetCustomLists.First(l => l.Id == SharePointNode.NewDestinationSentinelId);
        if (n.IsCreatingNewDestination && string.IsNullOrWhiteSpace(n.NewDestinationName))
            n.NewDestinationName = n.Name;
    }

    private void OnItemDestinationChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
    {
        if (e.PropertyName is nameof(SharePointNode.DestinationList) or nameof(SharePointNode.NewDestinationName))
            NextCommand.NotifyCanExecuteChanged();
    }

    [ObservableProperty] private bool _isConnectingTarget;

    // Editing the target URL invalidates any existing connection state. Without this, retyping the
    // URL — or clicking "Connect to Target" again for a DIFFERENT site without an explicit Disconnect
    // first — left SelectedTargetFolder/TargetLibraries pointing at the PREVIOUSLY connected site
    // while TargetUrl's text (and hence the Review screen's "To:" banner) showed the new,
    // correct-looking destination. CanGoNext's Step 2 gate only checks
    // `TargetConnected && SelectedTargetFolder != null` — both already true from the stale
    // connection — so nothing forced a re-pick before Next. Observed 2026-07-20: a copy intended for
    // one site instead copied into an unrelated, previously-connected site because of exactly this gap.
    partial void OnTargetUrlChanged(string value) { if (!_applyingPair) DisconnectTarget(); }

    [RelayCommand]
    private async Task ConnectTargetAsync()
    {
        _connectTargetCts?.Cancel();
        _connectTargetCts = new CancellationTokenSource();
        var ct = _connectTargetCts.Token;
        TargetUrl = NormalizeSiteUrl(TargetUrl);

        TargetStatus       = Loc.T("VM_Connecting");
        TargetConnected    = false;
        IsBusy             = true;
        IsConnectingTarget = true;
        try
        {
            if (ConnectionErrors.AdminCenterProblem(TargetUrl) is { } targetProblem) throw new ConnectionErrors.NotASiteAddressException(targetProblem);
            if (IsMultiTenant)
            {
                // Routing is by SharePoint host, so both sides on one host cannot use different sign-ins.
                if (Uri.TryCreate(SourceUrl.Trim(), UriKind.Absolute, out var srcUri)
                    && Uri.TryCreate(TargetUrl.Trim(), UriKind.Absolute, out var tgtUri)
                    && srcUri.Host.Equals(tgtUri.Host, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException(Loc.T("VM_SameTenantError"));

                await TargetAuthService.SignInForTenantAsync(TenantOf(TargetUrl), ct);
                ct.ThrowIfCancellationRequested();
                TargetSignedInUser = TargetAuthService.UserName ?? string.Empty;
                Router.RegisterHost(TargetUrl.Trim(), TargetAuthService);
            }

            TargetSiteId = await SpService.GetSiteIdAsync(TargetUrl.Trim());
            if (IsMultiTenant) await TargetAuthService.RememberAccountForTenantAsync(TenantOf(TargetUrl));
            ct.ThrowIfCancellationRequested();
            var libs = await SpService.GetLibrariesAsync(TargetSiteId, TargetUrl.Trim());
            ct.ThrowIfCancellationRequested();
            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                TargetLibraries.Clear();
                foreach (var lib in libs)
                    TargetLibraries.Add(lib);
            });
            TargetStatus    = Loc.T("VM_Connected");
            TargetConnected = true;
            Settings.TargetUrl = TargetUrl.Trim();
            Settings.Save();
            _ = RefreshToolAccessAsync();   // multi-tenant: the target sign-in now exists too
            _ = Task.Run(async () => { try { await SpService.RestorePendingMinorVersionsAsync(); } catch (Exception) { } });   // a library an earlier run left switched off is turned back on now, not only at the next copy

            // Pages scope: pages can only go into a Site Pages library (the SitePages API is
            // exclusive to BaseTemplate=119). Replace all target libraries with only Site Pages
            // and auto-select it — there is exactly one valid destination.
            if (IsPagesScope)
            {
                try
                {
                    var sitePagesTarget = await SpService.GetSitePagesLibraryAsync(TargetSiteId, TargetUrl.Trim());
                    if (sitePagesTarget != null)
                        System.Windows.Application.Current.Dispatcher.Invoke(() =>
                        {
                            TargetLibraries.Clear();
                            TargetLibraries.Add(sitePagesTarget);
                            SelectedTargetFolder = sitePagesTarget;
                        });
                }
                catch { /* non-critical */ }
            }

            // Library scope with individual item selection: load the target site's custom lists
            // so the user can pick a destination list in the Target step.
            if (CopyScope == CopyScope.Library)
            {
                try
                {
                    var lists = await SpService.GetCustomListsAsync(TargetUrl.TrimEnd('/'));
                    ct.ThrowIfCancellationRequested();
                    System.Windows.Application.Current.Dispatcher.Invoke(() =>
                    {
                        TargetCustomLists.Clear();
                        TargetCustomLists.Add(new ListPickerItem(SharePointNode.NewDestinationSentinelId, Loc.T("VM_CreateNewList")));
                        foreach (var (id, title, _) in lists)
                            TargetCustomLists.Add(new ListPickerItem(id, title));
                        // Lists were just (re)loaded from this target — drop choices made against another one.
                        foreach (var n in ItemDestinationNodes) { n.DestinationList = null; n.NewDestinationName = string.Empty; }
                        RebuildItemDestinations();
                    });
                }
                catch { /* non-critical — list picker just stays empty */ }
            }

            try { await TargetAuthService.GetSharePointTokenAsync(TargetUrl.Trim(), cancellationToken: ct); }
            catch
            {
                TargetStatus = Loc.T("VM_ConnectedConsentNote");
            }
        }
        catch (OperationCanceledException) { TargetStatus = string.Empty; }
        catch (Exception ex)              { SetTargetError(ex); }
        finally
        {
            IsBusy             = false;
            IsConnectingTarget = false;
        }
    }

    [RelayCommand]
    private void CancelConnectTarget()
    {
        _connectTargetCts?.Cancel();
        IsConnectingTarget = false;
        TargetStatus       = string.Empty;
        IsBusy             = false;
    }

    [RelayCommand]
    private void DisconnectTarget()
    {
        TargetConnected      = false;
        TargetStatus         = string.Empty;
        TargetSiteId         = string.Empty;
        SelectedTargetFolder = null;
        foreach (var n in ItemDestinationNodes) { n.DestinationList = null; n.NewDestinationName = string.Empty; }
        TargetLibraries.Clear();
        TargetCustomLists.Clear();
    }

    public async Task LoadTargetNodeChildrenAsync(SharePointNode node)
    {
        if (!node.HasChildren) return;
        if (!node.Children.Any(c => c.IsPlaceholder)) return;

        node.IsLoading = true;
        try
        {
            var children = await SpService.GetChildrenAsync(node.DriveId, node.Id, node.SiteId, node.SiteUrl, foldersOnly: true);
            System.Windows.Application.Current.Dispatcher.Invoke(() =>
            {
                node.Children.Clear();
                foreach (var child in children)
                {
                    child.Parent = node;
                    node.Children.Add(child);
                }
            });
        }
        catch { System.Windows.Application.Current.Dispatcher.Invoke(() => node.Children.Clear()); }
        finally { node.IsLoading = false; }
    }

}
