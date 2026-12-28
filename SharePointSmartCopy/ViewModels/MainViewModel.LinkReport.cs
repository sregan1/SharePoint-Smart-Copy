using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// Partial class MainViewModel: the link report of "Fix links to copied content" on the report step.
public partial class MainViewModel
{
    private string _lastLinkReportRunId = string.Empty;

    // "Links: 12 fixed, 3 left as they were" (empty when the option was off or nothing was found).
    [ObservableProperty] private string _linkReportSummary = string.Empty;
    [ObservableProperty] private bool _hasLinkReport;

    private void RefreshLinkReportState()
    {
        var any = LinkFixing.All.Count > 0;
        HasLinkReport = any;
        LinkReportSummary = any ? Loc.T("Link_Summary", LinkFixing.FixedCount, LinkFixing.LeftCount) : string.Empty;
    }

    // Saves the full list (every link looked at, what it was, what it became, and why a link was left) wherever the user chooses.
    [RelayCommand]
    private void ExportLinkReport()
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Filter   = Loc.T("VM_FilterCsvTxt"),
            FileName = $"{SiteUrlHelper.ReportFilenamePrefix(SourceUrl, TargetUrl, Settings.PrefixReportFilenamesWithSiteNames)}LinkReport_{DateTime.Now:yyyyMMdd_HHmmss}.csv",
        };
        if (dlg.ShowDialog() != true) return;
        try
        {
            System.IO.File.WriteAllLines(dlg.FileName, LinkFixing.CsvLines(), new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { StatusMessage = ex.Message; }
    }
}
