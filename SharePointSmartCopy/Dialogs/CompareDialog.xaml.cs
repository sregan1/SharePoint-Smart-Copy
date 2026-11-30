using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using CommunityToolkit.Mvvm.ComponentModel;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.Dialogs;

public partial class CompareDialog : Window
{
    private readonly SharePointService _spService;
    private readonly VerificationReportService _verificationReportService;
    private CancellationTokenSource? _compareCts;
    private SharePointNode? _selectedSourceNode;
    private SharePointNode? _selectedTargetNode;

    // Multi-tenant: signs in and registers a site's host before it is used (MainViewModel.PrepareSiteAccessAsync).
    // Null = single tenant, where nothing needs preparing.
    private readonly Func<string, bool, Task>? _prepareSite;

    public CompareDialog(SharePointService spService, Func<string, bool, Task>? prepareSite = null)
    {
        _spService = spService;
        _prepareSite = prepareSite;
        InitializeComponent();

        // A tick or untick in the several-items tree changes what Compare will do; the model is read after the binding has updated it.
        foreach (var ev in new[] { System.Windows.Controls.Primitives.ToggleButton.CheckedEvent, System.Windows.Controls.Primitives.ToggleButton.UncheckedEvent,
                                   System.Windows.Controls.Primitives.ToggleButton.IndeterminateEvent })
            SourceItemsTree.AddHandler(ev, new RoutedEventHandler((_, _) => Dispatcher.BeginInvoke(UpdateCompareEnabled, System.Windows.Threading.DispatcherPriority.Background)));

        _verificationReportService = new VerificationReportService(spService);
        var settings = AppSettings.Load();
        DataContext = new CompareViewModel
        {
            SourceUrl = settings.SourceUrl,
            TargetUrl = settings.TargetUrl,
        };
        // Seeds the checkbox from the user's last choice; the live IsChecked value (read in
        // CompareButton_Click, not this settings snapshot) is what actually gates a given run.
        DeepVerifyCheckBox.IsChecked = settings.DeepVerifyOfficeFiles;
    }

    private CompareViewModel VM => (CompareViewModel)DataContext;

    // Persisted immediately, same as HistoryDialog's checkbox — this dialog has no other commit
    // point (no "Next" step) to save on.
    private void DeepVerifyCheckBox_Changed(object sender, RoutedEventArgs e)
    {
        var settings = AppSettings.Load();
        settings.DeepVerifyOfficeFiles = DeepVerifyCheckBox.IsChecked == true;
        settings.Save();
    }

    // Closing the window must stop an in-flight compare — without this the scan of a potentially
    // large pair kept running headless after the dialog was gone (same reasoning as HistoryDialog).
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        // Esc is bound to Close, so one stray key press used to throw away a comparison that may have run for hours.
        if (CompareCancelButton.Visibility == Visibility.Visible && _compareCts is { IsCancellationRequested: false }
            && MessageBox.Show(this, Loc.T("Dlg_StopRunBody"), Loc.T("Dlg_StopRunTitle"),
                MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
        {
            e.Cancel = true;
            return;
        }
        _compareCts?.Cancel();
        base.OnClosing(e);
    }

    private async void SourceConnect_Click(object sender, RoutedEventArgs e)
    {
        var url = VM.SourceUrl.Trim();
        if (string.IsNullOrWhiteSpace(url)) return;
        if (ConnectionErrors.AdminCenterProblem(url) is { } sourceProblem)
        {
            VM.SourceStatus = Loc.T("Dlg_ConnectFailed", sourceProblem);
            _selectedSourceNode = null; UpdateCompareEnabled();   // the earlier tree no longer matches the address
            return;
        }

        _selectedSourceNode = null;
        UpdateCompareEnabled();
        VM.SourceStatus = Loc.T("Dlg_Connecting");
        VM.IsConnectingSource = true;
        try
        {
            if (_prepareSite != null) await _prepareSite(url, true);
            VM.SourceSiteId = await _spService.GetSiteIdAsync(url);
            var libs = await _spService.GetLibrariesAsync(VM.SourceSiteId, url);
            VM.SourceLibraries.Clear();
            foreach (var lib in libs) VM.SourceLibraries.Add(lib);
            // The several-items tree has its own nodes (it shows files and keeps ticks), loaded the same way.
            var itemLibs = await _spService.GetLibrariesAsync(VM.SourceSiteId, url);
            VM.SourceItemLibraries.Clear();
            foreach (var lib in itemLibs) VM.SourceItemLibraries.Add(lib);
            VM.SourceStatus = Loc.T("Dlg_Connected");
        }
        catch (Exception ex)
        {
            VM.SourceStatus = Loc.T("Dlg_ConnectFailed", ex.Message);
        }
        finally
        {
            VM.IsConnectingSource = false;
        }
    }

    private async void TargetConnect_Click(object sender, RoutedEventArgs e)
    {
        var url = VM.TargetUrl.Trim();
        if (string.IsNullOrWhiteSpace(url)) return;
        if (ConnectionErrors.AdminCenterProblem(url) is { } targetProblem)
        {
            VM.TargetStatus = Loc.T("Dlg_ConnectFailed", targetProblem);
            _selectedTargetNode = null; UpdateCompareEnabled();
            return;
        }

        _selectedTargetNode = null;
        UpdateCompareEnabled();
        VM.TargetStatus = Loc.T("Dlg_Connecting");
        VM.IsConnectingTarget = true;
        try
        {
            if (_prepareSite != null) await _prepareSite(url, false);
            VM.TargetSiteId = await _spService.GetSiteIdAsync(url);
            var libs = await _spService.GetLibrariesAsync(VM.TargetSiteId, url);
            VM.TargetLibraries.Clear();
            foreach (var lib in libs) VM.TargetLibraries.Add(lib);
            VM.TargetStatus = Loc.T("Dlg_Connected");
        }
        catch (Exception ex)
        {
            VM.TargetStatus = Loc.T("Dlg_ConnectFailed", ex.Message);
        }
        finally
        {
            VM.IsConnectingTarget = false;
        }
    }

    // Both trees are folders-only (see LoadChildrenAsync) — a compare root is always a library or
    // folder, never an individual file, matching TargetNodeTemplate's existing folder-picker semantics.
    private async void SourceTreeItem_Expanded(object sender, RoutedEventArgs e)
    {
        if (sender is TreeViewItem tvi && tvi.DataContext is SharePointNode node)
        { e.Handled = true; await LoadChildrenAsync(node); }
    }

    private async void SourceItemsTreeItem_Expanded(object sender, RoutedEventArgs e)
    {
        if (sender is TreeViewItem tvi && tvi.DataContext is SharePointNode node)
        { e.Handled = true; await LoadChildrenAsync(node, foldersOnly: false); }
    }

    private async void TargetTreeItem_Expanded(object sender, RoutedEventArgs e)
    {
        if (sender is TreeViewItem tvi && tvi.DataContext is SharePointNode node)
        { e.Handled = true; await LoadChildrenAsync(node); }
    }

    private async Task LoadChildrenAsync(SharePointNode node, bool foldersOnly = true)
    {
        if (!node.HasChildren) return;
        if (!node.Children.Any(c => c.IsPlaceholder)) return;

        node.IsLoading = true;
        try
        {
            var children = await _spService.GetChildrenAsync(node.DriveId, node.Id, node.SiteId, node.SiteUrl, foldersOnly: foldersOnly);
            node.Children.Clear();
            foreach (var child in children)
            {
                child.Parent = node;
                node.Children.Add(child);
            }
        }
        catch { node.Children.Clear(); }
        finally { node.IsLoading = false; }
    }

    private void SourceTree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        _selectedSourceNode = e.NewValue as SharePointNode;
        UpdateCompareEnabled();
    }

    private void TargetTree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        _selectedTargetNode = e.NewValue as SharePointNode;
        UpdateCompareEnabled();
    }

    // One library or folder against one library or folder (the default), or several ticked files and folders into one target folder.
    private bool ManyMode => ModeManyRadio?.IsChecked == true;

    private void CompareMode_Changed(object sender, RoutedEventArgs e)
    {
        if (SourceManyBorder == null) return;   // raised while the window is still being built
        SourceSingleBorder.Visibility = ManyMode ? Visibility.Collapsed : Visibility.Visible;
        SourceManyBorder.Visibility   = ManyMode ? Visibility.Visible : Visibility.Collapsed;
        UpdateCompareEnabled();
    }

    // The top-most ticked files and folders (a ticked folder stands for everything in it).
    private List<SharePointNode> TickedItems() =>
        VM.SourceItemLibraries.SelectMany(l => l.GetCheckedNodes()).Where(n => n.Type is NodeType.File or NodeType.Folder).ToList();

    private void UpdateCompareEnabled()
    {
        if (ManyMode)
        {
            var ticked = TickedItems();
            CompareButton.IsEnabled = ticked.Count > 0 && _selectedTargetNode != null;
            VM.SourceSelection = ticked.Count == 0
                ? Loc.T("Ui_CompareManyNone")
                : Loc.T("Ui_CompareManyTicked", ticked.Count.ToString(), string.Join(", ", ticked.Take(3).Select(n => n.Name)) + (ticked.Count > 3 ? "…" : ""));
            VM.TargetSelection = _selectedTargetNode == null ? Loc.T("Ui_CompareManyNoTarget") : Loc.T("Ui_CompareManyTarget", PathOf(_selectedTargetNode));
            return;
        }
        CompareButton.IsEnabled = _selectedSourceNode != null && _selectedTargetNode != null;
        VM.SourceSelection = SelectionText(_selectedSourceNode);
        VM.TargetSelection = SelectionText(_selectedTargetNode);
    }

    private static string PathOf(SharePointNode node)
    {
        var names = new List<string>();
        for (var n = node; n != null; n = n.Parent) names.Insert(0, n.Name);
        return string.Join(" › ", names);
    }

    // "Selected: Library › Folder › Subfolder", or what to do when nothing is selected yet.
    private static string SelectionText(SharePointNode? node)
    {
        if (node == null) return Loc.T("Ui_CompareNoSelection");
        return Loc.T(node.Parent == null ? "Ui_CompareSelectedLibrary" : "Ui_CompareSelectedFolder", PathOf(node));
    }

    private async void CompareButton_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedTargetNode == null) return;
        if (ManyMode ? TickedItems().Count == 0 : _selectedSourceNode == null) return;

        var settings = AppSettings.Load();
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("Dlg_FilterXlsx"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(VM.SourceUrl, VM.TargetUrl, settings.PrefixReportFilenamesWithSiteNames)}{(DeepVerifyCheckBox.IsChecked == true ? "Deep" : "")}CompareReport_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        _compareCts?.Dispose();
        _compareCts = new CancellationTokenSource();

        SourceUrlBox.IsEnabled        = false;
        TargetUrlBox.IsEnabled        = false;
        SourceConnectButton.IsEnabled = false;
        TargetConnectButton.IsEnabled = false;
        SourceTreeView.IsEnabled      = false;
        SourceItemsTree.IsEnabled     = false;
        ModeSingleRadio.IsEnabled     = false;
        ModeManyRadio.IsEnabled       = false;
        TargetTreeView.IsEnabled      = false;
        CompareButton.IsEnabled       = false;
        DeepVerifyCheckBox.IsEnabled  = false;
        CompareCancelButton.Visibility = Visibility.Visible;
        CompareStatus.Visibility       = Visibility.Visible;
        CompareStatus.Text             = Loc.T("Dlg_Scanning");

        // Live checkbox state, not a re-read of AppSettings — see HistoryDialog's identical field
        // comment for why this must come from the live UI at run time, not a settings snapshot.
        bool deepVerify   = DeepVerifyCheckBox.IsChecked == true;
        string compareName = deepVerify ? Loc.T("Dlg_DeepComparison") : Loc.T("Dlg_Comparison");

        try
        {
            // IsFolder=true, IsLibrary=true, TargetSubFolderPath="": forces the scan to start
            // exactly at the two picked nodes with no path-wrapping by name — VerificationReportService
            // otherwise assumes the target is "the destination container a copy landed in" and nests
            // an extra SourceName segment under it (see its own Merge/target-root comments). Here the
            // user picked both sides directly, so no such nesting should happen.
            //
            // Several items: each ticked file or folder is looked for BY NAME inside the target folder the user picked, which is how a copy
            // lands (IsLibrary false: the engine appends the item's own name under the target and labels the results with it).
            var roots = ManyMode
                ? TickedItems().Select(n => new VerificationRoot(
                        n.DriveId, n.Id, n.Name,
                        IsFolder: n.Type == NodeType.Folder, IsLibrary: false,
                        _selectedTargetNode.DriveId, _selectedTargetNode.Id, TargetSubFolderPath: "")).ToList()
                : new List<VerificationRoot>
                {
                    new VerificationRoot(
                        _selectedSourceNode!.DriveId, _selectedSourceNode.Id, _selectedSourceNode.Name,
                        IsFolder: true, IsLibrary: true,
                        _selectedTargetNode.DriveId, _selectedTargetNode.Id, TargetSubFolderPath: ""),
                };

            // Combine the persistent phase-status line with the most recent throttle/error notice —
            // identical pattern to HistoryDialog's VerifyButton_Click.
            string baseText = Loc.T("Dlg_Scanning");
            string noticeText = "";
            void UpdateStatus() =>
                CompareStatus.Text = string.IsNullOrEmpty(noticeText) ? baseText : $"{baseText}  {noticeText}";
            var onScanned = new Progress<VerificationReportService.ScanProgress>(p =>
            {
                baseText = Loc.T("Dlg_ScanningFound", p.SourceFilesFound.ToString("N0"), p.TargetFilesFound.ToString("N0"));
                UpdateStatus();
            });
            var onNotice = new Progress<string>(msg =>
            {
                if (msg.StartsWith('⚠'))
                {
                    noticeText = msg;
                    UpdateStatus();
                    var shown = msg;
                    _ = Task.Delay(TimeSpan.FromSeconds(10)).ContinueWith(_ =>
                        Dispatcher.BeginInvoke(() =>
                        {
                            if (noticeText == shown) { noticeText = ""; UpdateStatus(); }
                        }));
                }
                else
                {
                    baseText = msg;
                    UpdateStatus();
                }
            });

            var result = await _verificationReportService.RunAsync(
                roots, settings.MaxParallelCopies, activityLog: onNotice, progress: onScanned, _compareCts.Token, deepVerify);
            CompareStatus.Text = Loc.T("Dlg_WritingWorkbook");
            await Task.Run(() => ExcelReportWriter.Write(dlg.FileName, result));
            if (result.ScanErrors.Count > 0)
                MessageBox.Show(
                    Loc.T("Dlg_RootsNotScanned", result.ScanErrors.Count),
                    compareName, MessageBoxButton.OK, MessageBoxImage.Warning);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
        }
        catch (OperationCanceledException) { /* user cancelled — no message needed */ }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("Dlg_OpFailed", compareName, ex.Message), compareName, MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            SourceUrlBox.IsEnabled        = true;
            TargetUrlBox.IsEnabled        = true;
            SourceConnectButton.IsEnabled = true;
            TargetConnectButton.IsEnabled = true;
            SourceTreeView.IsEnabled      = true;
            SourceItemsTree.IsEnabled     = true;
            ModeSingleRadio.IsEnabled     = true;
            ModeManyRadio.IsEnabled       = true;
            TargetTreeView.IsEnabled      = true;
            UpdateCompareEnabled();
            DeepVerifyCheckBox.IsEnabled  = true;
            CompareCancelButton.Visibility = Visibility.Collapsed;
            CompareStatus.Visibility       = Visibility.Collapsed;
        }
    }

    private void CompareCancelButton_Click(object sender, RoutedEventArgs e) => _compareCts?.Cancel();

    private void Close_Click(object sender, RoutedEventArgs e) => Close();
}

// Dialog-local view model — a deliberately trimmed-down slice of MainViewModel's connect/browse
// state (no CopyScope, CurrentStep, versions, overwrite mode, or permissions concepts at all).
public partial class CompareViewModel : ObservableObject
{
    [ObservableProperty] private string _sourceSelection = Loc.T("Ui_CompareNoSelection");
    [ObservableProperty] private string _targetSelection = Loc.T("Ui_CompareNoSelection");
    [ObservableProperty] private string _sourceUrl = string.Empty;
    [ObservableProperty] private string _sourceStatus = string.Empty;
    [ObservableProperty] private string _sourceSiteId = string.Empty;
    [ObservableProperty] private ObservableCollection<SharePointNode> _sourceLibraries = [];
    [ObservableProperty] private ObservableCollection<SharePointNode> _sourceItemLibraries = [];
    [ObservableProperty] private bool _isConnectingSource;

    [ObservableProperty] private string _targetUrl = string.Empty;
    [ObservableProperty] private string _targetStatus = string.Empty;
    [ObservableProperty] private string _targetSiteId = string.Empty;
    [ObservableProperty] private ObservableCollection<SharePointNode> _targetLibraries = [];
    [ObservableProperty] private bool _isConnectingTarget;
}
