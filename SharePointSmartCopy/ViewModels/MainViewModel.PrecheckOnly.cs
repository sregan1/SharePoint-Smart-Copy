using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using System.Collections.ObjectModel;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// Partial class MainViewModel: the "Run pre-copy check" button on the Options step (Files scope). The check is the same one every copy runs
// right after its source scan; this runs it on its own, writes nothing, and leaves the user on the Options step.
public partial class MainViewModel
{
    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(RunPrecheckCommand))]
    private bool _isCheckingNow;

    // The line shown beside the button while it runs and after it finished.
    [ObservableProperty] private string _checkNowStatus = string.Empty;

    private CancellationTokenSource? _checkCts;

    [RelayCommand]
    private void CancelPrecheck() => _checkCts?.Cancel();

    private bool CanRunPrecheck() => !IsCheckingNow && !IsCopying && !IsBusy && IsFilesScope && CopyJobs.Count > 0;

    [RelayCommand(CanExecute = nameof(CanRunPrecheck))]
    private async Task RunPrecheckAsync()
    {
        if (CopyOptionsProblem is { Length: > 0 } unreadable) { CheckNowStatus = unreadable; return; }
        IsCheckingNow = true;
        CheckNowStatus = Loc.T("VM_CheckNowRunning");
        var scratch = new ObservableCollection<CopyResult>();   // the scan adds a row per file; they are not the report's rows
        try
        {
            using var cts = new CancellationTokenSource();
            _checkCts = cts;
            var verdict = (Checked: 0, Flagged: 0);
            var fixedNames = 0;
            CopyPreview? preview = null;
            await _copyService.ExecuteAsync(
                CopyJobs,
                scratch,
                new CopyRunOptions
                {
                    OverwriteMode        = OverwriteMode,
                    CopyVersions         = CopyVersions,
                    MaxParallel          = MaxParallelCopies,
                    MaxVersions          = 0,
                    CopyMode             = CopyMode,
                    CopyCustomColumns    = false,
                    ColumnMappings       = [],
                    PreserveMetadata     = PreserveMetadata,
                    CopyPermissions      = false,
                    PrecheckOnly         = true,
                    AutoFixNames         = AutoFixNames,
                    Filter               = BuildCopyFilter(),
                    OnNamesFixed         = new Progress<int>(n => fixedNames = n),
                    OnPreview            = new Progress<CopyPreview>(p => preview = p),
                    ConfirmPrecheckAsync = ConfirmPrecheckAsync,
                    OnPrecheckDone       = new Progress<(int Checked, int Flagged)>(r => verdict = r),
                },
                cts.Token);
            CheckNowStatus = (verdict.Flagged == 0
                ? Loc.T("VM_CheckNowPassed", verdict.Checked)
                : Loc.T("VM_CheckNowFlagged", verdict.Flagged, verdict.Checked))
                + (fixedNames > 0 ? " " + Loc.T("VM_CheckNowFixed", fixedNames) : string.Empty)
                + (preview is { } p ? " " + Loc.T("VM_CheckNowPreview", p.New, p.Replace, p.Skip) + (p.KeptBoth > 0 ? " " + Loc.T("VM_CheckNowKeptBoth", p.KeptBoth) : string.Empty)
                                      + (p.LeftOut > 0 ? " " + Loc.T("VM_CheckNowLeftOut", p.LeftOut) : string.Empty) : string.Empty);
        }
        catch (OperationCanceledException) { CheckNowStatus = Loc.T("VM_CheckNowCanceled"); }
        catch (Exception ex) { CheckNowStatus = Loc.T("VM_CheckNowFailed", ex.Message); }
        finally { _checkCts = null; IsCheckingNow = false; }
    }
}
