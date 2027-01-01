using SharePointSmartCopy.Localization;
using System.Windows;

namespace SharePointSmartCopy;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        // One tooltip timing everywhere: a short delay, and long enough on screen to read (only the info icons set their own).
        System.Windows.Controls.ToolTipService.InitialShowDelayProperty.OverrideMetadata(typeof(DependencyObject), new FrameworkPropertyMetadata(400));
        System.Windows.Controls.ToolTipService.ShowDurationProperty.OverrideMetadata(typeof(DependencyObject), new FrameworkPropertyMetadata(15000));
        var settings = Models.AppSettings.Load();
        Localization.Loc.Apply(settings.Language);
        Services.TokenCacheStore.Enabled = settings.RememberSignIn;
        settings.ApplyRetention();
        if (Localization.Loc.IsRtl)
            EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent,
                new RoutedEventHandler((s, _) => ((Window)s).FlowDirection = Localization.Loc.FlowDirection));
        Services.ThemeManager.Apply(settings.Theme);
        Services.TextCopySupport.Register();
        Services.DiagnosticsLog.Initialize();
        DispatcherUnhandledException += (_, args) =>
        {
            var ex  = args.Exception;
            Services.DiagnosticsLog.WriteCrash("Unhandled UI exception", ex);
            if (HeadlessRunner.IsRunning) { HeadlessRunner.EndAfterCrash(ex); return; }   // nobody could close a message box
            var msg = ex.Message;
            if (ex.InnerException != null)
                msg += "\n\n" + Loc.T("Dlg_InnerError", ex.InnerException.Message);
            MessageBox.Show(Loc.T("Dlg_UnexpectedError", msg),
                Loc.T("Dlg_ErrorTitle"), MessageBoxButton.OK, MessageBoxImage.Error);
            args.Handled = true;
        };

        // --run-job / --list-jobs: no window; the job runs and the process exits with a code (see HeadlessRunner).
        if (HeadlessRunner.IsCommandLine(e.Args)) { HeadlessRunner.Start(e.Args); return; }

        Services.Accessibility.Enable();
        InitDemoMode(e);
        if (_demoStarted) return;

        new MainWindow().Show();
    }

    protected override void OnExit(ExitEventArgs e)
    {
        base.OnExit(e);
        // Let queued log lines reach disk — Environment.Exit below would otherwise cut the writer off.
        Services.DiagnosticsLog.FlushAll();
        // Force-terminate the process so MSAL/Graph SDK background threads don't
        // keep the process alive after the main window closes.
        Environment.Exit(0);
    }

    private bool _demoStarted;
    partial void InitDemoMode(StartupEventArgs e);  // implemented in App.Demo.cs when present
}
