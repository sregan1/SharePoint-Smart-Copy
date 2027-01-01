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
        public override string ToString() => $"{Name}. {LastRunText} {ScheduleText} {CheckText}".Trim();   // what a screen reader calls the row
        public string Description => MainViewModel.DescribeJob(Job);
        public string LastRunText => Job.LastRun is { } t ? Loc.T("Ui_JobLastRun", t.ToString("g"), Job.LastResult) : Loc.T("Ui_JobNeverRun");
        public string ScheduleText { get; set; } = string.Empty;
        public string CheckText { get; init; } = string.Empty;
        public bool CheckFailed { get; init; }
    }

    // What "Check" found, by job name, while the window is open.
    private readonly Dictionary<string, (string Text, bool Failed)> _checks = new(StringComparer.OrdinalIgnoreCase);
    private Process? _checking;
    private bool _isChecking, _closed;

    private readonly Func<SavedJobSettings> _currentSettings;

    // currentSettings: the app registrations and people mapping an imported job gets when its entry names none.
    public SavedJobsDialog(Func<SavedJobSettings> currentSettings)
    {
        _currentSettings = currentSettings;
        InitializeComponent();
        Loaded += async (_, _) => await ReloadAsync();
        Closed += (_, _) =>
        {
            _closed = true;
            try { _checking?.Kill(); } catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception) { }   // it just ended
        };
    }

    // The only one selected: what opens, schedules or changes a job works on one.
    private Row? Selected => JobList.SelectedItems.Count == 1 ? JobList.SelectedItem as Row : null;
    private List<Row> SelectedRows => JobList.Items.Cast<Row>().Where(r => JobList.SelectedItems.Contains(r)).ToList();   // in the order of the list

    private async Task ReloadAsync()
    {
        var keep = SelectedRows.Select(r => r.Name).ToHashSet();
        var rows = SavedJobStore.LoadAll().Select(j => _checks.TryGetValue(j.Name, out var c) ? new Row { Job = j, CheckText = c.Text, CheckFailed = c.Failed } : new Row { Job = j }).ToList();
        JobList.ItemsSource = rows;
        EmptyHint.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        foreach (var row in rows.Where(r => keep.Contains(r.Name))) JobList.SelectedItems.Add(row);
        if (JobList.SelectedItems.Count == 0) JobList.SelectedItem = rows.FirstOrDefault();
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
        var any = JobList.SelectedItems.Count > 0;
        RunBtn.IsEnabled = DeleteBtn.IsEnabled = ExportBtn.IsEnabled = any;
        CheckBtn.IsEnabled = any && !_isChecking;
        OpenBtn.IsEnabled = ScheduleBtn.IsEnabled = NotifyBtn.IsEnabled = Selected != null;
        Unschedule.IsEnabled = !string.IsNullOrEmpty(Selected?.ScheduleText);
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
        var names = SelectedRows.Select(r => r.Name).ToList();
        if (names.Count == 0 || string.IsNullOrEmpty(JobScheduler.ExePath)) return;
        var start = new ProcessStartInfo(JobScheduler.ExePath) { UseShellExecute = false };
        foreach (var a in (string[])[names.Count == 1 ? "--run-job" : "--run-jobs", .. names, "--sign-in"]) start.ArgumentList.Add(a);
        try
        {
            Process.Start(start)?.Dispose();
            StatusText.Text = names.Count == 1 ? Loc.T("Ui_JobStarted", names[0]) : Loc.T("Ui_JobsStarted", names.Count);
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { StatusText.Text = ex.Message; }
    }

    // Looks up the sites, libraries, folders and paths of the selected jobs in a process of its own (as a run does), so the wizard behind
    // this window keeps what it holds.
    private async void Check_Click(object sender, RoutedEventArgs e)
    {
        var names = SelectedRows.Select(r => r.Name).ToList();
        if (_isChecking || names.Count == 0 || string.IsNullOrEmpty(JobScheduler.ExePath)) return;
        _isChecking = true;
        UpdateButtons();
        try
        {
            for (var i = 0; i < names.Count && !_closed; i++)
            {
                StatusText.Text = Loc.T("Ui_JobChecking", names[i], i + 1, names.Count);
                using var check = Process.Start(new ProcessStartInfo(JobScheduler.ExePath)
                {
                    UseShellExecute = false, RedirectStandardOutput = true, StandardOutputEncoding = System.Text.Encoding.UTF8,
                    ArgumentList = { "--check-job", names[i], "--sign-in" },
                })!;
                _checking = check;
                var said = (await check.StandardOutput.ReadToEndAsync()).Trim();
                await check.WaitForExitAsync();
                _checking = null;
                if (_closed) return;
                _checks[names[i]] = (said.Length > 0 ? said : Loc.T("Ui_JobCheckNoAnswer"), check.ExitCode != 0);
                await ReloadAsync();
            }
            StatusText.Text = Loc.T("Ui_JobChecked", names.Count, names.Count(n => _checks.TryGetValue(n, out var c) && c.Failed));
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException or System.IO.IOException) { StatusText.Text = ex.Message; }
        finally { _checking = null; _isChecking = false; UpdateButtons(); }
    }

    private void Export_Click(object sender, RoutedEventArgs e)
    {
        var jobs = SelectedRows.Select(r => r.Job).ToList();
        if (jobs.Count == 0) return;
        var file = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Dlg_FilterJson"), FileName = (jobs.Count == 1 ? SavedJobStore.FileSafe(jobs[0].Name) : "saved-jobs") + ".json" };
        if (file.ShowDialog(this) != true) return;
        try { System.IO.File.WriteAllText(file.FileName, JobImport.Export(jobs)); StatusText.Text = Loc.T("Ui_JobExported", jobs.Count, file.FileName); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { StatusText.Text = ex.Message; }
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

    private async void Import_Click(object sender, RoutedEventArgs e)
    {
        var file = new Microsoft.Win32.OpenFileDialog { Filter = Loc.T("Dlg_FilterJson"), CheckFileExists = true };
        if (file.ShowDialog(this) != true) return;
        JobImport.Result read;
        try { read = JobImport.Parse(System.IO.File.ReadAllText(file.FileName), _currentSettings()); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException or System.Text.Json.JsonException)
        {
            MessageBox.Show(this, ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var jobs = read.Jobs.ToList();
        var skipped = read.Skipped.ToList();
        var earlier = new Dictionary<SavedJob, SavedJob>();
        foreach (var job in jobs) if (SavedJobStore.Find(job.Name) is { } stored) earlier[job] = stored;
        var existing = earlier.Keys.ToList();
        if (existing.Count > 0)
        {
            var answer = MessageBox.Show(this, Loc.T("Ui_JobImportReplace", Lines(existing.Select(j => j.Name))), Title,
                MessageBoxButton.YesNoCancel, MessageBoxImage.Question, MessageBoxResult.No);
            if (answer == MessageBoxResult.Cancel) return;
            if (answer == MessageBoxResult.No)
                foreach (var job in existing) { jobs.Remove(job); skipped.Add((job.Name, Loc.T("Job_ImportExists"))); }
        }

        var imported = new List<string>();
        foreach (var job in jobs)
        {
            if (earlier.TryGetValue(job, out var replaced)) job.KeepNotificationsOf(replaced);
            try { SavedJobStore.Save(job); imported.Add(job.Name); }
            catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { skipped.Add((job.Name, ex.Message)); }
        }
        await ReloadAsync();

        var text = Loc.T("Ui_JobImportDone", imported.Count);
        if (imported.Count > 0) text += "\n" + Lines(imported);
        if (skipped.Count > 0) text += "\n\n" + Loc.T("Ui_JobImportSkipped") + "\n" + Lines(skipped.Select(s => $"{s.Name}: {s.Why}"));
        MessageBox.Show(this, text, Title, MessageBoxButton.OK, skipped.Count > 0 ? MessageBoxImage.Warning : MessageBoxImage.Information);

        // a message box does not scroll
        static string Lines(IEnumerable<string> all)
        {
            var list = all.ToList();
            return string.Join("\n", list.Take(20)) + (list.Count > 20 ? $"\n… (+{list.Count - 20})" : string.Empty);
        }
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
        var names = SelectedRows.Select(r => r.Name).ToList();
        if (names.Count == 0) return;
        var question = names.Count == 1 ? Loc.T("Ui_JobDeleteConfirm", names[0]) : Loc.T("Ui_JobsDeleteConfirm", names.Count, string.Join("\n", names.Take(20)) + (names.Count > 20 ? "\n…" : string.Empty));
        if (MessageBox.Show(this, question, Title, MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
        foreach (var name in names)
        {
            // always asked for: the list reads the schedules after it opens, so an empty schedule line does not mean there is none
            var problem = await JobScheduler.DeleteAsync(name);
            SavedJobStore.Delete(name);
            _checks.Remove(name);
            if (problem != null) StatusText.Text = problem;
        }
        await ReloadAsync();
    }

    private void Close_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
