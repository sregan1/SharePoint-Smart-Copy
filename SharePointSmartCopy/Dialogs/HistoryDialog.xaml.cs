using SharePointSmartCopy.Localization;
using System.Collections.Generic;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.Dialogs;

public partial class HistoryDialog : Window
{
    private List<SavedReportSummary> _reports = [];
    private readonly VerificationReportService _verificationReportService;
    private CancellationTokenSource? _verifyCts;

    // Multi-tenant: signs in and registers both sites (and the run's drives) before a verify — see
    // MainViewModel.PrepareReportAccessAsync. Null = single tenant, nothing to prepare.
    private readonly Func<SavedReportSummary, Task>? _prepareReport;

    // Opens the identity mapping with a run's unresolved users (owner = this dialog). Null = no cross-tenant UI.
    private readonly Action<Window, IReadOnlyList<UnresolvedUser>>? _mapUnresolved;

    public HistoryDialog(
        SharePointService spService,
        Func<SavedReportSummary, Task>? prepareReport = null,
        Action<Window, IReadOnlyList<UnresolvedUser>>? mapUnresolved = null)
    {
        InitializeComponent();
        _prepareReport = prepareReport;
        _mapUnresolved = mapUnresolved;
        if (mapUnresolved != null) MapUsersButton.Visibility = Visibility.Visible;
        _verificationReportService = new VerificationReportService(spService);
        DetailHeader.Text = Loc.T("Dlg_LoadingRuns");
        // Seeds the checkbox from the user's last choice; the live IsChecked value (read in
        // VerifyButton_Click, not this settings snapshot) is what actually gates a given run.
        DeepVerifyCheckBox.IsChecked = AppSettings.Load().DeepVerifyOfficeFiles;
        _ = LoadReportsAsync();
    }

    // Set when the user clicks Resume: the caller (MainWindow) reads it after the dialog closes and
    // restores that run into the wizard. The dialog itself doesn't touch the wizard.
    public SavedReportSummary? ResumeReport { get; private set; }

    private void MapUsersButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary report || _mapUnresolved == null) return;
        if (report.UnresolvedUsers.Count == 0)
        {
            MessageBox.Show(this, Loc.T("Dlg_NoUnresolvedUsers"), Title, MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        _mapUnresolved(this, report.UnresolvedUsers);
    }

    private void ResumeButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary report || report.Roots.Count == 0) return;
        ResumeReport = report;
        Close();
    }

    // Persisted immediately, same as MainViewModel's DeepVerifyOfficeFiles setter — this dialog
    // has no other commit point (no "Next" step) to save on.
    private void DeepVerifyCheckBox_Changed(object sender, RoutedEventArgs e)
    {
        var settings = AppSettings.Load();
        settings.DeepVerifyOfficeFiles = DeepVerifyCheckBox.IsChecked == true;
        settings.Save();
    }

    // Off the UI thread: on a tenant with several very large (100,000+-file) runs in its history,
    // reading and parsing all 50 saved report files synchronously in the constructor is what made
    // the window itself pause before appearing. LoadSummaries (not LoadAll) additionally skips
    // materializing each report's Items array — see SavedReportSummary — so this is fast even before
    // accounting for the background thread.
    private async Task LoadReportsAsync()
    {
        await ReportHistoryService.Pending;   // the run that just ended may still be on its way to disk
        _reports = await Task.Run(ReportHistoryService.LoadSummaries);
        ReportList.ItemsSource = null;
        ReportList.ItemsSource = _reports;

        ReportListLoading.Visibility = Visibility.Collapsed;
        ReportList.Visibility        = Visibility.Visible;
        DetailHeader.Text = _reports.Count == 0 ? Loc.T("Dlg_NoRuns") : Loc.T("Dlg_SelectRun");
    }

    // Closing the window must stop an in-flight verification — without this the scan of a
    // potentially 100k-file pair kept running headless after the dialog was gone.
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        // Esc is bound to Close, so one stray key press used to throw away a verification that may have run for hours.
        if (VerifyCancelButton.Visibility == Visibility.Visible && _verifyCts is { IsCancellationRequested: false }
            && MessageBox.Show(this, Loc.T("Dlg_StopRunBody"), Loc.T("Dlg_StopRunTitle"),
                MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
        {
            e.Cancel = true;
            return;
        }
        _verifyCts?.Cancel();
        base.OnClosing(e);
    }

    private async void ReportList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        var report     = ReportList.SelectedItem as SavedReportSummary;
        bool hasSelection = report != null;

        DeleteButton.IsEnabled  = hasSelection;
        ExportButton.IsEnabled  = hasSelection;
        SummaryCards.Visibility = hasSelection ? Visibility.Visible : Visibility.Collapsed;
        EmptyHint.Visibility    = hasSelection ? Visibility.Collapsed : Visibility.Visible;

        bool canVerify = hasSelection && report!.Roots.Count > 0;
        // Only a cross-tenant run that left someone unresolved has anyone to map.
        MapUsersButton.IsEnabled = hasSelection && report!.UnresolvedUsers.Count > 0;
        // Resume / run again needs the run's saved selection, same as Verify.
        ResumeButton.IsEnabled = canVerify;
        ResumeButton.ToolTip = hasSelection && !canVerify
            ? Loc.T("Dlg_ResumeNoSelection")
            : Loc.T("Ui_ResumeRunHint");
        VerifyButton.IsEnabled = canVerify;
        VerifyButton.ToolTip = hasSelection && !canVerify
            ? Loc.T("Dlg_PredatesVerification")
            : null;

        if (report == null)
        {
            DetailHeader.Text      = Loc.T("Dlg_SelectRun");
            DetailGrid.ItemsSource = null;
            return;
        }

        DetailHeader.Text = Loc.T("Dlg_RunSummary", report.DisplayDate, report.TotalCount, report.DurationDisplay);
        SuccessCard.Text  = report.SuccessCount.ToString();
        FailedCard.Text   = report.FailedCount.ToString();
        SkippedCard.Text  = report.SkippedCount.ToString();
        (SucceededBox.Tag, FailedBox.Tag, SkippedBox.Tag) = (report.SuccessCount, report.FailedCount, report.SkippedCount);   // a card is colored only when it counts something
        ((Converters.SitePathConverter)Resources["SitePath"]).KeepSite = report.IsMultiSite;                                  // the paths leave the site out unless there are several

        // Items lives only in the full report on disk (see SavedReportSummary) — load it now that
        // this specific run's detail is actually being viewed, not for every row up front. Parsed
        // off the UI thread: a 100k-item run is tens of MB of JSON and froze the window for
        // seconds when parsed inside SelectionChanged. Guarded against selection changing again
        // while the load is in flight.
        DetailGrid.ItemsSource = null;
        try
        {
            var id    = report.Id;
            var items = await Task.Run(() => ReportHistoryService.LoadFull(id)?.Items ?? []);
            if (ReferenceEquals(ReportList.SelectedItem, report))
                DetailGrid.ItemsSource = items;
        }
        catch
        {
            DetailHeader.Text = Loc.T("Dlg_RunLoadFailed");
        }
    }

    private void DeleteButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary report) return;

        var result = MessageBox.Show(
            Loc.T("Dlg_DeleteReportPrompt", report.DisplayDate),
            Loc.T("Dlg_DeleteReportTitle"), MessageBoxButton.YesNo, MessageBoxImage.Question);

        if (result != MessageBoxResult.Yes) return;

        ReportHistoryService.Delete(report.Id);
        _ = LoadReportsAsync();
    }

    private void ExportButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary summary) return;
        var report = ReportHistoryService.LoadFull(summary.Id);
        if (report == null) return;

        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("Dlg_FilterCsv"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(report.SourceUrl, report.TargetUrl, AppSettings.Load().PrefixReportFilenamesWithSiteNames)}CopyReport_{report.Id}.csv"
        };
        if (dlg.ShowDialog() != true) return;

        SaveAndOpen(dlg.FileName, () => System.IO.File.WriteAllBytes(dlg.FileName, CsvReportExport.ReportBytes(report)));
    }

    // Says so when the file cannot be written, which is usually because it is still open in Excel.
    private void SaveAndOpen(string path, Action save)
    {
        try
        {
            save();
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            MessageBox.Show(this, ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    // Who ran what and how it ended, for every run on this PC (AuditLog), also those whose report is gone.
    private void AuditButton_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Dlg_FilterCsv"), FileName = $"SmartCopy-audit-{Environment.MachineName}-{DateTime.Now:yyyyMMdd}.csv" };
        if (dlg.ShowDialog(this) != true) return;
        try
        {
            if (!AuditLog.Export(dlg.FileName)) { MessageBox.Show(this, Loc.T("Audit_None"), Title, MessageBoxButton.OK, MessageBoxImage.Information); return; }
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { MessageBox.Show(this, ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning); }
    }

    // The link report of a run that used "Fix links to copied content": the CSV kept beside the run, saved where the user chooses.
    private void LinkReportButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary summary || !summary.HasLinkReport) return;
        var source = ReportHistoryService.LinkReportPath(summary.Id);
        if (!System.IO.File.Exists(source)) { MessageBox.Show(this, Loc.T("Dlg_LinkReportMissing"), Title, MessageBoxButton.OK, MessageBoxImage.Information); return; }
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("Dlg_FilterCsv"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(summary.SourceUrl, summary.TargetUrl, AppSettings.Load().PrefixReportFilenamesWithSiteNames)}LinkReport_{summary.Id}.csv"
        };
        if (dlg.ShowDialog() != true) return;
        SaveAndOpen(dlg.FileName, () => System.IO.File.Copy(source, dlg.FileName, overwrite: true));
    }

    private async void VerifyButton_Click(object sender, RoutedEventArgs e)
    {
        if (ReportList.SelectedItem is not SavedReportSummary report || report.Roots.Count == 0) return;

        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("Dlg_FilterXlsx"),
            // "DeepVerificationReport_" when the deep Office-file pass is on, so the file is
            // distinguishable from a standard verification at a glance. Live checkbox state.
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(report.SourceUrl, report.TargetUrl, AppSettings.Load().PrefixReportFilenamesWithSiteNames)}{(DeepVerifyCheckBox.IsChecked == true ? "Deep" : "")}VerificationReport_{report.Id}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        _verifyCts?.Dispose();
        _verifyCts = new CancellationTokenSource();

        ReportList.IsEnabled   = false;
        DeleteButton.IsEnabled = false;
        ExportButton.IsEnabled = false;
        VerifyButton.IsEnabled = false;
        DeepVerifyCheckBox.IsEnabled = false;
        VerifyCancelButton.Visibility = Visibility.Visible;
        VerifyStatus.Visibility = Visibility.Visible;
        VerifyStatus.Text = Loc.T("Dlg_Scanning");

        // Live checkbox state, not a re-read of AppSettings from disk — see the field's own doc comment
        // on why deep-verify must be captured from the live UI at run time. Read before the try so the
        // catch/finally can also label the run "Deep verification" when the deep Office-file pass is on.
        bool deepVerify   = DeepVerifyCheckBox.IsChecked == true;
        string verifyName = deepVerify ? Loc.T("Dlg_DeepVerification") : Loc.T("Dlg_Verification");

        try
        {
            if (_prepareReport != null) await _prepareReport(report);
            var roots    = VerificationRoot.FromSavedReport(report.Roots);
            var settings = AppSettings.Load();
            var maxParallel = settings.MaxParallelCopies;

            // Combine the persistent phase-status line with the most recent throttle/error notice
            // (if any) so a long Retry-After wait shows up instead of just leaving the base text
            // frozen, which looked indistinguishable from a hang.
            string baseText = Loc.T("Dlg_Scanning");
            string noticeText = "";
            void UpdateStatus() =>
                VerifyStatus.Text = string.IsNullOrEmpty(noticeText) ? baseText : $"{baseText}  {noticeText}";
            var onScanned = new Progress<VerificationReportService.ScanProgress>(p =>
            {
                baseText = Loc.T("Dlg_ScanningFound", p.SourceFilesFound.ToString("N0"), p.TargetFilesFound.ToString("N0"));
                UpdateStatus();
            });
            var onNotice = new Progress<string>(msg =>
            {
                // "⚠"-prefixed messages (throttle waits, scan errors) are genuinely transient blips —
                // something that JUST happened, not an ongoing state — and self-clear after 10s so
                // they don't stay glued to the line for the rest of a multi-hour run once resolved.
                // Everything else (scan-complete summaries, and — critically — the deep-verify pass's
                // own "N need deep verification" / "Deep-verifying: N/Total" / "complete" messages)
                // is real ongoing phase progress and replaces the PERSISTENT base text instead.
                // Before this split, deep-verify progress went through the same self-clearing path as
                // throttle notices — and since deep-verify downloads/compares one Office file at a
                // time and can easily take longer than 10s per file (large files, throttling, low
                // parallelism), the status line would blank back to the stale "Scanning… found X
                // source, Y target" text between updates, making an actively-running deep verify look
                // stalled or cut off.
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
                roots, maxParallel, activityLog: onNotice, progress: onScanned, _verifyCts.Token, deepVerify, autoFixNames: report.AutoFixNames,
                linkFixedFiles: report.LinkFixedFiles);
            VerifyStatus.Text = Loc.T("Dlg_WritingWorkbook");
            // Off the UI thread: ClosedXML builds the whole workbook in memory and SaveAs is
            // CPU-heavy — a 100k-row run froze the window for a long time.
            await Task.Run(() => ExcelReportWriter.Write(dlg.FileName, result));
            if (result.ScanErrors.Count > 0)
                MessageBox.Show(
                    Loc.T("Dlg_RootsNotScanned", result.ScanErrors.Count),
                    verifyName, MessageBoxButton.OK, MessageBoxImage.Warning);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
        }
        catch (OperationCanceledException) { /* user cancelled — no message needed */ }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("Dlg_OpFailed", verifyName, ex.Message), verifyName, MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            ReportList.IsEnabled   = true;
            DeleteButton.IsEnabled = ReportList.SelectedItem != null;
            ExportButton.IsEnabled = ReportList.SelectedItem != null;
            VerifyButton.IsEnabled = ReportList.SelectedItem is SavedReportSummary r && r.Roots.Count > 0;
            DeepVerifyCheckBox.IsEnabled = true;
            VerifyCancelButton.Visibility = Visibility.Collapsed;
            VerifyStatus.Visibility = Visibility.Collapsed;
        }
    }

    private void VerifyCancelButton_Click(object sender, RoutedEventArgs e) => _verifyCts?.Cancel();

    private void Close_Click(object sender, RoutedEventArgs e) => Close();
}
