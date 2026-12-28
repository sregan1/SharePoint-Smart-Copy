using System.Globalization;
using System.Windows;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.Dialogs;

// When a saved job should run on its own: once, every day or every week, at a time of day. The Task Scheduler does the rest.
public partial class ScheduleJobDialog : Window
{
    public JobScheduler.Frequency Frequency =>
        OnceRadio.IsChecked == true ? JobScheduler.Frequency.Once : WeeklyRadio.IsChecked == true ? JobScheduler.Frequency.Weekly : JobScheduler.Frequency.Daily;
    public TimeOnly Time { get; private set; }
    public DayOfWeek Day { get; private set; }
    public DateOnly? OnceDate { get; private set; }

    // Set when the job should also run while nobody is signed in to Windows. Handed to the Task Scheduler, which keeps it; never saved here.
    public string? WindowsPassword { get; private set; }

    public ScheduleJobDialog(string jobName, bool canRunSignedOut = false)
    {
        InitializeComponent();
        UnattendedPanel.Visibility = canRunSignedOut ? Visibility.Visible : Visibility.Collapsed;
        PasswordLabel.Text = Loc.T("Ui_JobWindowsPassword", JobScheduler.CurrentUser);
        TitleText.Text = Loc.T("Ui_JobScheduleTitle", jobName);
        foreach (var d in Enum.GetValues<DayOfWeek>()) DayBox.Items.Add(CultureInfo.CurrentCulture.DateTimeFormat.GetDayName(d));
        DayBox.SelectedIndex = (int)DayOfWeek.Saturday;
        DateBox.Text = DateTime.Today.ToString("d", CultureInfo.CurrentCulture);
        Freq_Changed(null, null!);
    }

    private void Freq_Changed(object? sender, RoutedEventArgs e)
    {
        if (DayBox == null || DateBox == null) return;   // raised while the controls are still being created
        var weekly = Frequency == JobScheduler.Frequency.Weekly;
        var once = Frequency == JobScheduler.Frequency.Once;
        DayBox.Visibility = DayLabel.Visibility = weekly ? Visibility.Visible : Visibility.Collapsed;
        DateBox.Visibility = DateLabel.Visibility = once ? Visibility.Visible : Visibility.Collapsed;
    }

    private void Unattended_Changed(object sender, RoutedEventArgs e) =>
        PasswordPanel.Visibility = UnattendedBox.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;

    private void Create_Click(object sender, RoutedEventArgs e)
    {
        if (!TimeOnly.TryParse(TimeBox.Text, CultureInfo.CurrentCulture, out var time)) { Say(Loc.T("Ui_JobBadTime", TimeBox.Text)); return; }
        Time = time;
        Day = (DayOfWeek)Math.Max(0, DayBox.SelectedIndex);
        if (Frequency == JobScheduler.Frequency.Once)
        {
            if (!DateOnly.TryParse(DateBox.Text, CultureInfo.CurrentCulture, out var date)) { Say(Loc.T("Ui_JobBadDate", DateBox.Text)); return; }
            if (date.ToDateTime(time) <= DateTime.Now) { Say(Loc.T("Ui_JobPastTime")); return; }
            OnceDate = date;
        }
        WindowsPassword = null;
        if (UnattendedBox.IsChecked == true)
        {
            if (PasswordBox.Password.Length == 0) { Say(Loc.T("Ui_JobNeedPassword")); return; }
            WindowsPassword = PasswordBox.Password;
        }
        DialogResult = true;
    }

    private void Say(string text) { ProblemText.Text = text; ProblemText.Visibility = Visibility.Visible; }
    private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
