using SharePointSmartCopy.Localization;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using SharePointSmartCopy.Dialogs;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy;

public partial class MainWindow : Window
{
    private MainViewModel VM => (MainViewModel)DataContext;

    public MainWindow() : this(null) { }

    internal MainWindow(MainViewModel? vm)
    {
        InitializeComponent();
        DataContext = vm ?? new MainViewModel();
        ((System.Collections.ObjectModel.ObservableCollection<CopyResult>)VM.CopyResults)
            .CollectionChanged += ProgressList_CollectionChanged;
        // Real launches only (demo mode passes its own view model).
        if (vm == null) { _ = RecoverInterruptedRunsAsync(); VM.ShowCertificateWarnings(); }

        AttachViewModel();
        Loaded += (_, _) => FocusStepInput();
        // The ⓘ help icons are focusable now (Tab reaches them); show their text when they get focus.
        AddHandler(GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler(HelpIcon_GotKeyboardFocus), true);
        AddHandler(LostKeyboardFocusEvent, new KeyboardFocusChangedEventHandler(HelpIcon_LostKeyboardFocus), true);
    }

    // ── View model hookup ─────────────────────────────────────────────────────

    private MainViewModel? _attachedVm;

    // Re-run whenever the window gets a NEW view model (Start New Copy replaces it).
    private void AttachViewModel()
    {
        if (_attachedVm != null) _attachedVm.PropertyChanged -= Vm_PropertyChanged;
        _attachedVm = VM;
        ShowOptionColumns();
        // The view model never shows UI itself — this is how it asks "are you sure?".
        VM.ConfirmAction = (title, message) =>
            MessageBox.Show(this, message, title, MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No)
                == MessageBoxResult.Yes;
        // The pre-copy check found names or paths SharePoint would reject: list them and let the user cancel
        // or copy the rest. Only ever called when something was flagged; a clean check never interrupts.
        VM.ConfirmPrecheckAction = issues =>
            new Dialogs.PrecheckDialog(issues, VM.IsCheckingNow) { Owner = this }.ShowDialog() == true;
        // Yes = copy anyway, No = open the user mapping (the copy does not start), Cancel = go back.
        VM.ConfirmNoUserMappingAction = (title, message) =>
        {
            var choice = MessageBox.Show(this, message, title, MessageBoxButton.YesNoCancel, MessageBoxImage.Warning, MessageBoxResult.Cancel);
            if (choice == MessageBoxResult.No) OpenIdentityMapping(this, null);
            return choice == MessageBoxResult.Yes;
        };
        VM.PropertyChanged += Vm_PropertyChanged;
    }

    private void Vm_PropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        switch (e.PropertyName)
        {
            // A long run finished while the user was elsewhere: flash the taskbar button.
            case nameof(MainViewModel.IsReadyForReport) when VM.IsReadyForReport && !IsActive:
                FlashTaskbar();
                break;
            case nameof(MainViewModel.CurrentStep):
                FocusStepInput();
                break;
            // The Site column of the live copy log only takes room during a multi-site run (a GridViewColumn cannot bind its width).
            case nameof(MainViewModel.SiteColumnWidth):
                ProgressSiteColumn.Width = VM.SiteColumnWidth;
                ReportSiteColumn.Visibility = VM.IsMultiSiteRun ? Visibility.Visible : Visibility.Collapsed;
                break;
            case nameof(MainViewModel.PermColumnWidth):
            case nameof(MainViewModel.CustomFieldColumnWidth):
                ShowOptionColumns();
                break;
        }
    }

    // The permission and custom-field columns of the copy log and the report only take room when that option is on.  Set from here for the
    // same reason as the site column: list columns are outside the visual tree, so a binding to the window never resolves.
    private void ShowOptionColumns()
    {
        ProgressPermColumn.Width               = VM.PermColumnWidth;
        ProgressPermDetailsColumn.Width        = VM.PermDetailsColumnWidth;
        ProgressCustomFieldColumn.Width        = VM.CustomFieldColumnWidth;
        ProgressCustomFieldDetailsColumn.Width = VM.CustomFieldDetailsColumnWidth;
        ReportPermColumn.Visibility        = ReportPermDetailsColumn.Visibility        = VM.PermColumnWidth > 0 ? Visibility.Visible : Visibility.Collapsed;
        ReportCustomFieldColumn.Visibility = ReportCustomFieldDetailsColumn.Visibility = VM.CustomFieldColumnWidth > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    // In a narrow window the count cards and buttons above the report list wrap to more rows: the page scrolls sooner, so the list keeps some.
    private void ReportScroll_SizeChanged(object sender, SizeChangedEventArgs e) => ReportPanel.MinHeight = e.NewSize.Width < 850 ? 640 : 480;

    // Puts the cursor where the user will type next: the URL box on the Source and Target steps.
    private void FocusStepInput()
    {
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () =>
        {
            TextBox? box = VM.CurrentStep switch { 0 => SourceUrlBox, 2 => TargetUrlBox, _ => null };
            if (box is { IsVisible: true, IsEnabled: true }) box.Focus();
        });
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct FLASHWINFO
    {
        public uint cbSize;
        public IntPtr hwnd;
        public uint dwFlags;
        public uint uCount;
        public uint dwTimeout;
    }

    [DllImport("user32.dll")]
    private static extern bool FlashWindowEx(ref FLASHWINFO pwfi);

    private void FlashTaskbar()
    {
        var handle = new WindowInteropHelper(this).Handle;
        if (handle == IntPtr.Zero) return;
        // FLASHW_ALL | FLASHW_TIMERNOFG: flash caption and taskbar button until the window is brought forward.
        var info = new FLASHWINFO
        {
            cbSize    = (uint)Marshal.SizeOf<FLASHWINFO>(),
            hwnd      = handle,
            dwFlags   = 0x00000003 | 0x0000000C,
            uCount    = uint.MaxValue,
            dwTimeout = 0,
        };
        FlashWindowEx(ref info);
    }

    private static void HelpIcon_GotKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (e.NewFocus is TextBlock { ToolTip: ToolTip tip } icon)
        {
            tip.PlacementTarget = icon;
            tip.IsOpen = true;
        }
    }

    private static void HelpIcon_LostKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (e.OldFocus is TextBlock { ToolTip: ToolTip tip })
            tip.IsOpen = false;
    }

    private void OpenSettings_Click(object sender, RoutedEventArgs e) => SettingsButton_Click(sender, e);

    // Single-tenant card on the Connect step: the explanatory text under the registration picker is folded away by default.
    private void SingleTenantMore_Click(object sender, RoutedEventArgs e)
    {
        var show = SingleTenantMorePanel.Visibility != Visibility.Visible;
        SingleTenantMorePanel.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
        SingleTenantMoreBtn.Content = Loc.T(show ? "Ui_ShowLess" : "Ui_ShowMore");
    }

    // Clicking the Failed / Skipped tile on the report filters the list to those items.
    private void FailedTile_Click(object sender, MouseButtonEventArgs e)
        => VM.FileResultFilter = ResultFilterKind.Failed;

    private void SkippedTile_Click(object sender, MouseButtonEventArgs e)
        => VM.FileResultFilter = ResultFilterKind.Skipped;

    // The summary tiles are Borders, so they need their own keyboard activation (Tab reaches them via Focusable).
    private void FailedTile_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key is not (Key.Enter or Key.Space)) return;
        VM.FileResultFilter = ResultFilterKind.Failed;
        e.Handled = true;
    }

    private void SkippedTile_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key is not (Key.Enter or Key.Space)) return;
        VM.FileResultFilter = ResultFilterKind.Skipped;
        e.Handled = true;
    }

    // Drag handle under the live activity feed: make it taller or shorter.
    private void ActivityResize_DragDelta(object sender, System.Windows.Controls.Primitives.DragDeltaEventArgs e)
    {
        var current = double.IsInfinity(ActivityFeedBorder.MaxHeight)
            ? ActivityFeedBorder.ActualHeight
            : ActivityFeedBorder.MaxHeight;
        ActivityFeedBorder.MaxHeight = Math.Clamp(current + e.VerticalChange, 60, 600);
    }

    // ── Window caption buttons (custom chrome) ────────────────────────────────

    private void Minimize_Click(object sender, RoutedEventArgs e)
        => WindowState = WindowState.Minimized;

    private void MaximizeRestore_Click(object sender, RoutedEventArgs e)
        => WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;

    // A borderless (WindowStyle=None) window maximizes to the full monitor bounds, overflowing the
    // work area so its bottom edge — the navigation footer with the View Report / Next button — is
    // hidden under the taskbar/off-screen. Constrain the maximized size to the monitor work area.
    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        var handle = new WindowInteropHelper(this).Handle;
        HwndSource.FromHwnd(handle)?.AddHook(WindowProc);
    }

    private IntPtr WindowProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        const int WM_GETMINMAXINFO = 0x0024;
        if (msg == WM_GETMINMAXINFO)
        {
            var mmi = Marshal.PtrToStructure<MINMAXINFO>(lParam);
            const int MONITOR_DEFAULTTONEAREST = 0x00000002;
            var monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
            if (monitor != IntPtr.Zero)
            {
                var info = new MONITORINFO { cbSize = Marshal.SizeOf<MONITORINFO>() };
                GetMonitorInfo(monitor, ref info);
                var work = info.rcWork;
                var screen = info.rcMonitor;
                // Position/size relative to the monitor so the maximized window exactly fills the
                // work area (excludes the taskbar) instead of the whole screen.
                mmi.ptMaxPosition.X = work.Left - screen.Left;
                mmi.ptMaxPosition.Y = work.Top - screen.Top;
                mmi.ptMaxSize.X     = work.Right - work.Left;
                mmi.ptMaxSize.Y     = work.Bottom - work.Top;
                // Preserve the window's own minimum-size constraints while maximized.
                mmi.ptMinTrackSize.X = (int)MinWidth;
                mmi.ptMinTrackSize.Y = (int)MinHeight;
                Marshal.StructureToPtr(mmi, lParam, true);
            }
            handled = true;
        }
        return IntPtr.Zero;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr MonitorFromWindow(IntPtr hwnd, int flags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

    [StructLayout(LayoutKind.Sequential)]
    private struct POINT { public int X; public int Y; }

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT { public int Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential)]
    private struct MINMAXINFO
    {
        public POINT ptReserved;
        public POINT ptMaxSize;
        public POINT ptMaxPosition;
        public POINT ptMinTrackSize;
        public POINT ptMaxTrackSize;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MONITORINFO
    {
        public int cbSize;
        public RECT rcMonitor;
        public RECT rcWork;
        public int dwFlags;
    }

    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        // One stray click on X used to end a multi-hour copy with no warning.
        if (!VM.ConfirmCloseDuringRun())
        {
            e.Cancel = true;
            return;
        }
        base.OnClosing(e);
        VM.CancelAllOperations();
    }

    protected override void OnClosed(EventArgs e)
    {
        base.OnClosed(e);
        VM.WriteAuditIfWaiting();
        Services.ReportHistoryService.Pending.Wait(TimeSpan.FromSeconds(60));   // it never needs this thread
        // Force-kill the process — MSAL/Graph SDK create threads that outlive WPF's
        // Dispatcher shutdown, causing the process to linger in Task Manager.
        Environment.Exit(0);
    }

    private void CloseWindow_Click(object sender, RoutedEventArgs e)
        => Close();

    // Names the wizard's current setup and keeps it as a saved job (run again from here, or unattended with --run-job, or scheduled).
    private void SaveJob_Click(object sender, RoutedEventArgs e)
    {
        if (VM.CopyOptionsProblem is { Length: > 0 } problem) { ShowToast(problem); return; }   // it could never run
        var suggested = $"{SitePair.ShortUrl(VM.SourceUrl)} to {SitePair.ShortUrl(VM.TargetUrl)}";
        var dlg = new Dialogs.SaveJobDialog(VM.BuildSavedJob(suggested)) { Owner = this };
        if (dlg.ShowDialog() != true) return;
        try
        {
            Services.SavedJobStore.Save(dlg.Job);
            ShowToast(Loc.T("Ui_SaveJobSaved", dlg.Job.Name));
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { ShowToast(ex.Message); }
    }

    private async void SavedJobsButton_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new Dialogs.SavedJobsDialog(VM.BuildSavedJobSettings) { Owner = this };
        dlg.ShowDialog();
        if (dlg.OpenJob is not { } job) return;
        // async void: nothing may escape here or it would crash the app.
        try
        {
            if (VM.IsCopying) { ShowToast(Loc.T("Dlg_ResumeBusy")); return; }
            var problem = await VM.ApplySavedJobAsync(job);
            if (problem != null) { ShowToast(problem); return; }
            VM.CurrentStep = 3;
            VM.NextCommand.NotifyCanExecuteChanged();
        }
        catch (Exception ex) { ShowToast(Loc.T("Dlg_ResumeFailed", ex.Message)); }
    }

    private async void HistoryButton_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new HistoryDialog(VM.SpService,
            r => VM.PrepareReportAccessAsync(r.SourceUrl, r.TargetUrl, r.Roots),
            (owner, users) => OpenIdentityMapping(owner, users)) { Owner = this };
        dlg.ShowDialog();
        if (dlg.ResumeReport is not { } report) return;

        // async void: nothing may escape here or it would crash the app.
        try
        {
            if (VM.IsCopying) { ShowToast(Loc.T("Dlg_ResumeBusy")); return; }
            await VM.ResumeFromReportAsync(report);
        }
        catch (Exception ex)
        {
            ShowToast(Loc.T("Dlg_ResumeFailed", ex.Message));
        }
    }

    // Turns any run whose journal was never completed (the app closed or crashed mid-copy) into an
    // "Interrupted" History entry — see RunJournal.
    private async Task RecoverInterruptedRunsAsync()
    {
        try
        {
            var recovered = await Task.Run(Services.RunJournal.RecoverInterrupted);
            if (recovered > 0) ShowToast(Loc.T("Dlg_InterruptedRecovered", recovered));
        }
        catch { /* recovery is a convenience; never disturb startup */ }
    }

    private void CompareButton_Click(object sender, RoutedEventArgs e)
        => new CompareDialog(VM.SpService, (url, isSource) => VM.PrepareSiteAccessAsync(url, isSource)) { Owner = this }.ShowDialog();

    private void SettingsButton_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SettingsDialog(VM.Settings, VM.AuthService, VM.TargetAuthService) { Owner = this };
        if (dlg.ShowDialog() == true)
        {
            VM.ApplySettings(dlg.Result);
            ShowToast(Loc.T("Dlg_SettingsSaved"));
        }
    }

    // Shows a transient bottom-center notification for ~3 seconds.
    private System.Windows.Threading.DispatcherTimer? _toastTimer;
    private void ShowToast(string message)
    {
        ToastText.Text = message;
        ToastHost.Visibility = Visibility.Visible;
        _toastTimer?.Stop();
        _toastTimer = new System.Windows.Threading.DispatcherTimer
        {
            Interval = TimeSpan.FromSeconds(3)
        };
        _toastTimer.Tick += (_, _) =>
        {
            _toastTimer.Stop();
            ToastHost.Visibility = Visibility.Collapsed;
        };
        _toastTimer.Start();
    }

    private void SiteContentSelectAll_Click(object sender, RoutedEventArgs e)
    { if ((sender as FrameworkElement)?.DataContext is SiteChoice c) VM.SetSiteContentChecked(c, true); }

    private void SiteContentDeselectAll_Click(object sender, RoutedEventArgs e)
    { if ((sender as FrameworkElement)?.DataContext is SiteChoice c) VM.SetSiteContentChecked(c, false); }

    // Opening a site's "Choose what to copy": its libraries are read now (a closed row costs nothing).
    private async void SiteContent_Expanded(object sender, RoutedEventArgs e)
    {
        if (e.OriginalSource is Expander && sender is Expander ex && ex.DataContext is SiteChoice choice)
            await VM.LoadSiteContentAsync(choice);
    }

    private async void SourceTreeItem_Expanded(object sender, RoutedEventArgs e)
    {
        if (sender is TreeViewItem tvi && tvi.DataContext is SharePointNode node)
        { e.Handled = true; await VM.LoadNodeChildrenAsync(node); }
    }

    private void SourceNode_CheckChanged(object sender, RoutedEventArgs e)
        => VM.NotifySelectionChanged();

    // Cycles folder/library and custom-list nodes through three states:
    //   false → true  (select this node + all children)
    //   true  → null  (deselect this node only; children stay checked)
    //   null  → false (deselect this node + all children)
    // For custom lists: null = items-only (no structure). For folders: null = indeterminate
    // (parent header unchecked, sub-items still checked). Files/list items: plain toggle.
    private void SourceCheckBox_PreviewClick(object sender, MouseButtonEventArgs e)
    {
        if ((sender as CheckBox)?.DataContext is not SharePointNode node)
            return;
        CycleSourceCheck(node);
        e.Handled = true;
    }

    // Space does the same as the mouse: WPF's own three-state cycle would otherwise leave a file or item in the
    // indeterminate state (and skip the items-only step on lists and folders).
    private void SourceCheckBox_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Space || (sender as CheckBox)?.DataContext is not SharePointNode node)
            return;
        CycleSourceCheck(node);
        e.Handled = true;
    }

    private void CycleSourceCheck(SharePointNode node)
    {
        bool isFolder = node.Type is NodeType.Folder or NodeType.Library;
        node.IsChecked = ((node.IsCustomList && node.HasChildren) || isFolder)
            ? node.IsChecked switch
              {
                  false => true,   // unchecked → all selected
                  true  => null,   // all selected → parent only deselected
                  _     => false   // indeterminate → all deselected
              }
            : node.IsChecked != true;
        VM.NotifySelectionChanged();
    }

    private async void ExpandAll_Click(object sender, RoutedEventArgs e)
    {
        VM.IsBusy = true;
        try { await VM.ExpandAllSourceAsync(); }
        finally { VM.IsBusy = false; }
    }

    private void CollapseAll_Click(object sender, RoutedEventArgs e) => VM.CollapseAllSource();

    private void SelectAll_Click(object sender, RoutedEventArgs e)
    { VM.SelectAllSource(true); VM.NotifySelectionChanged(); }

    private void DeselectAll_Click(object sender, RoutedEventArgs e)
    { VM.SelectAllSource(false); VM.NotifySelectionChanged(); }

    private async void TargetTreeItem_Expanded(object sender, RoutedEventArgs e)
    {
        if (sender is TreeViewItem tvi && tvi.DataContext is SharePointNode node)
        { e.Handled = true; await VM.LoadTargetNodeChildrenAsync(node); }
    }

    private void TargetTree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        if (e.NewValue is SharePointNode node) VM.SelectedTargetFolder = node;
    }

    private void InfoIcon_Click(object sender, MouseButtonEventArgs e)
    {
        if (sender is FrameworkElement fe && fe.ToolTip is ToolTip tt)
        {
            if (tt.IsOpen)
            {
                tt.StaysOpen = false;
                tt.IsOpen = false;
            }
            else
            {
                tt.PlacementTarget = fe;
                tt.StaysOpen = true;
                tt.IsOpen = true;
            }
            e.Handled = true;
        }
    }

    private bool _autoScrollQueued;
    private void ProgressList_CollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        // Coalesce auto-scroll: scrolling to the bottom on EVERY add forces a layout pass per item,
        // which saturates the UI thread on huge copies (tens of thousands of rows). Queue at most one
        // pending scroll at Background priority; rapid bursts of adds collapse to a single scroll once
        // the UI thread goes idle.
        if (_autoScrollQueued) return;
        _autoScrollQueued = true;
        Dispatcher.BeginInvoke(() =>
        {
            _autoScrollQueued = false;
            if (ProgressList.Items.Count > 0)
                ProgressList.ScrollIntoView(ProgressList.Items[^1]);
        }, System.Windows.Threading.DispatcherPriority.Background);
    }

    private void IdentityMapping_Click(object sender, RoutedEventArgs e) => OpenIdentityMapping(this, null);

    // "Map these users…" on the report: the people the last run could not find, ready to be mapped.
    private void MapUnresolved_Click(object sender, RoutedEventArgs e) => OpenIdentityMapping(this, VM.UnresolvedUsers);

    // One entry point for every way into the mapping table (Source step, Target step, report, History).
    // prefill = people to add as rows; owner = whichever window it was opened from.
    private void OpenIdentityMapping(Window owner, IReadOnlyList<UnresolvedUser>? prefill)
    {
        var dlg = new IdentityMappingDialog(VM.Settings, prefill,
            // "Check in target" works once there is a target URL (multi-tenant mode).
            VM.CanCheckTargetUsers ? (email => VM.CheckTargetUserAsync(email)) : null, VM.EffectiveIdentityMapping) { Owner = owner };
        if (dlg.ShowDialog() != true) return;

        VM.UseIdentityMapping(null);   // the saved mapping is now the one in Settings
        // Coming from a run: say plainly what saving does NOT do. Copy-if-newer skips files that are up to
        // date, so their authors are not re-stamped — only a re-run with Overwrite (or new files) picks the
        // mapping up. A toast is too brief for that.
        if (prefill is { Count: > 0 })
            MessageBox.Show(owner, Loc.T("Dlg_MappingSavedRerun"), Loc.T("Ui_IdentityMapping"),
                MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void StartNewCopy_Click(object sender, RoutedEventArgs e)
    {
        DataContext = new MainViewModel(VM.AuthService, existingTargetAuthService: VM.TargetAuthService);
        ((System.Collections.ObjectModel.ObservableCollection<CopyResult>)VM.CopyResults)
            .CollectionChanged += ProgressList_CollectionChanged;
        AttachViewModel();
    }

    // ── Mode tile click handlers ───────────────────────────────────────────────

    private void ModeFiles_Click(object sender, RoutedEventArgs e)
    {
        VM.ColumnMappings.Clear();
        VM.CopyScope = CopyScope.Files;
        _ = VM.LoadLibrariesAsync();
    }

    private void ModeLibrary_Click(object sender, RoutedEventArgs e)
    {
        VM.ColumnMappings.Clear();
        VM.CopyScope = CopyScope.Library;
        _ = VM.LoadLibrariesAsync();
    }

    private void ModeSite_Click(object sender, RoutedEventArgs e)
    {
        VM.ColumnMappings.Clear();
        VM.CopyScope = CopyScope.Site;
        VM.PrepareSitePicker();
        _ = VM.LoadLibrariesAsync();
    }

    private void ModePages_Click(object sender, RoutedEventArgs e)
    {
        VM.ColumnMappings.Clear();
        VM.CopyScope = CopyScope.Pages;
        _ = VM.LoadPageLibraryAsync();
    }

    // Forms and Flows are related tools, not copy scopes: they open their own dialogs, wired to the sign-ins
    // already made here (single tenant = one shared sign-in; multi-tenant = source and target each use theirs).
    private void ModeForms_Click(object sender, RoutedEventArgs e)
        => new FormsDialog(VM.AuthService, VM.TargetAuthService, VM.IsMultiTenant, VM.TargetRegistrationName) { Owner = this }.ShowDialog();

    // The "permission missing" tip is the message an administrator needs; a tooltip cannot be selected, so it is copied from here.
    private static void CopyTip(string tip)
    {
        try { if (tip.Length > 0) Clipboard.SetText(tip); } catch (System.Runtime.InteropServices.ExternalException) { /* clipboard busy */ }
    }
    private void CopyFormsTip_Click(object sender, RoutedEventArgs e) => CopyTip(VM.FormsBlockedTip);
    private void CopyTeamsTip_Click(object sender, RoutedEventArgs e) => CopyTip(VM.TeamsBlockedTip);

    private void ModeTeams_Click(object sender, RoutedEventArgs e)
        => new TeamsDialog(VM.AuthService, VM.TargetAuthService, VM.IsMultiTenant,
            VM.IsMultiTenant ? VM.Settings.TargetRegistration : VM.Settings.ActiveRegistration,   // single tenant: the one registration in use, even if a target index is left over from multi-tenant
            () => VM.SpService.Identity,
            (owner, users) =>
            {
                var dlg = new IdentityMappingDialog(VM.Settings, users,
                    VM.CanCheckTargetUsers ? (email => VM.CheckTargetUserAsync(email)) : null, VM.EffectiveIdentityMapping) { Owner = owner };
                if (dlg.ShowDialog() != true) return false;
                VM.UseIdentityMapping(null);   // the saved mapping is now the one in Settings
                return true;
            },
            VM.SpService, VM.CopyEngine, VM.MaxParallelCopies,
            ct => VM.SignInSourceForToolsAsync(ct),
            ct => VM.SignInTargetForToolsAsync(ct),
            VM.Settings.ActiveRegistration,
            (isSource, ct) => VM.GetConnectedRootAsync(isSource, ct)) { Owner = this }.ShowDialog();

    private bool _openingFlows;

    private async void ModeFlows_Click(object sender, RoutedEventArgs e)
    {
        if (_openingFlows) return;   // the permission check takes a moment: a double-click must not open two dialogs
        _openingFlows = true;
        try
        {
        // Packages need nothing beyond Graph; only live copy needs the Power Automate permissions, so a missing one
        // disables just that option (with the reason) instead of the whole tool.
        var liveBlockedTip = await VM.GetFlowsLiveBlockedTipAsync();
        var dialog = CreateFlowsDialog();
        if (liveBlockedTip is not null) dialog.DisableLiveCopy(liveBlockedTip);
        dialog.ShowDialog();
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            MessageBox.Show(this, ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        finally { _openingFlows = false; }
    }

    private FlowsDialog CreateFlowsDialog()
        => Named(new FlowsDialog(VM.SpService, (url, isSource, ct) => VM.PrepareSiteAccessAsync(url, isSource, ct),
            isSource => isSource || !VM.IsMultiTenant ? VM.SignedInUser : VM.TargetSignedInUser,   // single tenant: one shared sign-in
            isSource => (isSource ? VM.AuthService : VM.TargetAuthService).TenantId,
            (ct, force) => VM.TargetAuthService.GetFormsTokenAsync(ct, force),
            (ct, force) => VM.AuthService.GetFormsTokenAsync(ct, force),
            ct => VM.SignInSourceForToolsAsync(ct),
            ct => VM.SignInTargetForToolsAsync(ct),
            (isSource, ct) => VM.GetConnectedRootAsync(isSource, ct),
            // Live flow copy: single tenant uses the one shared sign-in for both sides; two tenants use each side's own.
            (isSource, ct) => (isSource || !VM.IsMultiTenant ? VM.AuthService : VM.TargetAuthService).GetFlowTokenAsync(ct),
            (isSource, ct) => (isSource || !VM.IsMultiTenant ? VM.AuthService : VM.TargetAuthService).GetPowerAppsTokenAsync(ct),
            VM.SourceUrl, VM.TargetUrl, VM.IsMultiTenant,
            (isSource, org, ct) => (isSource || !VM.IsMultiTenant ? VM.AuthService : VM.TargetAuthService).GetDataverseTokenAsync(org, ct))
            { Owner = this, AutoLoadEnvironments = true, SignInTargetIfNeeded = ct => VM.EnsureTargetSignedInAsync(ct) });

    // The live-copy cards are headed by the app registrations chosen on the first screen.
    private FlowsDialog Named(FlowsDialog dialog)
    {
        var source = VM.Settings.ActiveRegistration?.DisplayName ?? string.Empty;
        dialog.SetRegistrationNames(source, VM.IsMultiTenant ? VM.Settings.TargetRegistration?.DisplayName ?? source : source);
        return dialog;
    }

    // ── Step 4 Copy log column sorting ───────────────────────────────────────────

    // Sort member for each copy-log column, in the column order of the ListView's GridView. Matching on
    // the header TEXT (the old approach) only worked in English — the headers are localized — and it
    // never covered the custom-field columns.
    static readonly string[] _columnSortMembers =
    [
        "FileName", "SiteLabel", "Status", "SourcePath", "TargetPath", "VersionsCopied", "ErrorMessage",
        "PermissionStatus", "PermissionDetails", "CustomFieldStatus", "CustomFieldDetails",
    ];

    private GridViewColumnHeader? _sortHeader;
    private SortAdorner?          _sortAdorner;

    private void ProgressList_ColumnHeaderClick(object sender, RoutedEventArgs e)
    {
        if (e.OriginalSource is not GridViewColumnHeader header ||
            header.Role == GridViewColumnHeaderRole.Padding ||
            header.Column == null ||
            ProgressList.View is not GridView gridView)
            return;
        int columnIndex = gridView.Columns.IndexOf(header.Column);
        if (columnIndex < 0 || columnIndex >= _columnSortMembers.Length) return;
        var sortBy = _columnSortMembers[columnIndex];

        var dir = (_sortHeader == header && _sortAdorner?.Direction == ListSortDirection.Ascending)
            ? ListSortDirection.Descending
            : ListSortDirection.Ascending;

        if (_sortAdorner != null && _sortHeader != null)
            AdornerLayer.GetAdornerLayer(_sortHeader)?.Remove(_sortAdorner);

        _sortAdorner = new SortAdorner(header, dir);
        AdornerLayer.GetAdornerLayer(header)?.Add(_sortAdorner);
        _sortHeader  = header;

        VM.CopyResultsView.SortDescriptions.Clear();
        VM.CopyResultsView.SortDescriptions.Add(new SortDescription(sortBy, dir));
    }

    sealed class SortAdorner(UIElement element, ListSortDirection direction) : Adorner(element)
    {
        static readonly Geometry AscGeometry  = Geometry.Parse("M 0 4 L 3.5 0 L 7 4 Z");
        static readonly Geometry DescGeometry = Geometry.Parse("M 0 0 L 3.5 4 L 7 0 Z");

        public ListSortDirection Direction { get; } = direction;

        protected override void OnRender(DrawingContext dc)
        {
            base.OnRender(dc);
            if (AdornedElement.RenderSize.Width < 20) return;
            var brush = Application.Current.TryFindResource("AccentBrush") as Brush ?? Brushes.SteelBlue;
            dc.PushTransform(new TranslateTransform(
                AdornedElement.RenderSize.Width - 15,
                (AdornedElement.RenderSize.Height - 5) / 2));
            dc.DrawGeometry(brush, null,
                Direction == ListSortDirection.Ascending ? AscGeometry : DescGeometry);
            dc.Pop();
        }
    }

    private void CopyCustomColumns_Changed(object sender, RoutedEventArgs e)
    {
        VM.OnPropertyChanged(nameof(VM.MappingButtonLabel));
    }

    private async void ConfigureMappings_Click(object sender, RoutedEventArgs e)
    {
        // Columns are loaded in the background when step 2 → 3 advances.
        // Wait here so the dialog always has data, even if the user clicks immediately.
        if (VM._columnLoadTask != null)
            await VM._columnLoadTask;
        var dlg = new ColumnMappingDialog(VM) { Owner = this };
        dlg.ShowDialog();
        VM.OnPropertyChanged(nameof(VM.MappingButtonLabel));
    }
}
