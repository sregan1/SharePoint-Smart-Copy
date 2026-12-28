using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy.Dialogs;

// The saved copy jobs: open one in the wizard to review it, run it in the background now, schedule it with the Windows Task Scheduler, or delete it.
// ShowDialog() == true with OpenJob set: the caller loads that job into the wizard.
public partial class SavedJobsDialog : Window
{
    public SavedJob? OpenJob { get; private set; }

    private sealed class Row
    {
        public required SavedJob Job { get; init; }
        public string Name => Job.Name;
        public string Description => MainViewModel.DescribeJob(Job);
        public string LastRunText => Job.LastRun is { } t ? Loc.T("Ui_JobLastRun", t.ToString("g"), Job.LastResult) : Loc.T("Ui_JobNeverRun");
        public string ScheduleText { get; set; } = string.Empty;
    }

    public SavedJobsDialog()
    {
        InitializeComponent();
        Loaded += async (_, _) => await ReloadAsync();
    }

    private Row? Selected => JobList.SelectedItem as Row;

    private async Task ReloadAsync()
    {
        var keep = Selected?.Name;
        var rows = SavedJobStore.LoadAll().Select(j => new Row { Job = j }).ToList();
        JobList.ItemsSource = rows;
        EmptyHint.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        JobList.SelectedItem = rows.FirstOrDefault(r => r.Name == keep) ?? rows.FirstOrDefault();
        UpdateButtons();
        // The schedule lines come from the Task Scheduler (one call per job, in the background).
        foreach (var row in rows)
        {
            var next = await JobScheduler.NextRunAsync(row.Name);
            row.ScheduleText = next == null ? string.Empty : string.IsNullOrEmpty(next) ? Loc.T("Ui_JobScheduled") : Loc.T("Ui_JobNextRun", next);
        }
        JobList.Items.Refresh();
        UpdateButtons();
    }

    private void UpdateButtons()
    {
        var has = Selected != null;
        OpenBtn.IsEnabled = RunBtn.IsEnabled = ScheduleBtn.IsEnabled = NotifyBtn.IsEnabled = DeleteBtn.IsEnabled = has;
        Unschedule.IsEnabled = has && !string.IsNullOrEmpty(Selected!.ScheduleText);
    }

    private void JobList_SelectionChanged(object sender, SelectionChangedEventArgs e) => UpdateButtons();

    private void Open_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null) return;
        OpenJob = Selected.Job;
        DialogResult = true;
    }

    private void RunNow_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null || string.IsNullOrEmpty(JobScheduler.ExePath)) return;
        try
        {
            Process.Start(new ProcessStartInfo(JobScheduler.ExePath) { UseShellExecute = false, ArgumentList = { "--run-job", Selected.Name, "--sign-in" } });
            StatusText.Text = Loc.T("Ui_JobStarted", Selected.Name);
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { StatusText.Text = ex.Message; }
    }

    private async void Schedule_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null) return;
        var dlg = new ScheduleJobDialog(Selected.Name, Selected.Job.UsesOnlyCertificates(AppSettings.Load())) { Owner = this };
        if (dlg.ShowDialog() != true) return;
        var problem = await JobScheduler.CreateAsync(Selected.Name, dlg.Frequency, dlg.Time, dlg.Day, dlg.OnceDate, dlg.WindowsPassword);
        StatusText.Text = problem ?? Loc.T("Ui_JobScheduleCreated", Selected.Name);
        await ReloadAsync();
    }

    // Who is told when the job ends, changed without setting the whole copy up again.
    private async void Notify_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null || SavedJobStore.Find(Selected.Name) is not { } job) return;   // read again: a run may have written its result meanwhile
        var dlg = new SaveJobDialog(job, notificationsOnly: true) { Owner = this };
        if (dlg.ShowDialog() != true) return;
        try { SavedJobStore.Save(dlg.Job); StatusText.Text = Loc.T("Ui_SaveJobSaved", dlg.Job.Name); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { StatusText.Text = ex.Message; }
        await ReloadAsync();
    }

    private async void Unschedule_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null) return;
        var problem = await JobScheduler.DeleteAsync(Selected.Name);
        StatusText.Text = problem ?? Loc.T("Ui_JobScheduleRemoved", Selected.Name);
        await ReloadAsync();
    }

    private async void Delete_Click(object sender, RoutedEventArgs e)
    {
        if (Selected == null) return;
        if (MessageBox.Show(this, Loc.T("Ui_JobDeleteConfirm", Selected.Name), Title, MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
        if (!string.IsNullOrEmpty(Selected.ScheduleText)) await JobScheduler.DeleteAsync(Selected.Name);
        SavedJobStore.Delete(Selected.Name);
        await ReloadAsync();
    }

    private void Close_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
