using System.Windows;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy.Dialogs;

// "Save as job": names the wizard's current setup and says who to tell when an unattended run ends. ShowDialog() == true: Job holds the result
// (a job with the same name is replaced after the user agrees). With notificationsOnly it changes who is told by an existing job, nothing else.
public partial class SaveJobDialog : Window
{
    public SavedJob Job { get; }

    private readonly bool _notificationsOnly;

    public SaveJobDialog(SavedJob job, bool notificationsOnly = false)
    {
        InitializeComponent();
        Job = job;
        _notificationsOnly = notificationsOnly;
        if (notificationsOnly)
        {
            Title = TitleText.Text = job.Name;
            NameLabel.Visibility = NameBox.Visibility = Visibility.Collapsed;
            if (job.IsWebhookUnreadable) Say(Loc.T("Job_NotifyWebhookUnreadable"));
        }
        SummaryText.Text = notificationsOnly ? MainViewModel.DescribeJob(job) : Loc.T("Ui_SaveJobSummary", MainViewModel.DescribeJob(job));
        NameBox.Text = job.Name;
        WebhookBox.Text = job.NotifyWebhookUrl;
        EmailBox.Text = job.NotifyEmail;
        OnlyProblemsBox.IsChecked = job.NotifyOnlyOnProblems;
        DetailsBox.IsChecked = job.NotifyWithDetails;
        UpdateChoices();
        NotifyExpander.IsExpanded = notificationsOnly || WebhookBox.Text.Length > 0 || EmailBox.Text.Length > 0 || job.IsWebhookUnreadable;
        Loaded += (_, _) => { if (notificationsOnly) EmailBox.Focus(); else { NameBox.Focus(); NameBox.SelectAll(); } };
    }

    // What to tell means nothing until there is somebody to tell.
    private void UpdateChoices() => OnlyProblemsBox.IsEnabled = DetailsBox.IsEnabled = WebhookBox.Text.Trim().Length > 0 || EmailBox.Text.Trim().Length > 0 || Job.IsWebhookUnreadable;
    private void Address_TextChanged(object sender, System.Windows.Controls.TextChangedEventArgs e) { if (Job != null) UpdateChoices(); }

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        var name = NameBox.Text.Trim();
        if (name.Length == 0) { Say(Loc.T("Ui_SaveJobNeedName")); return; }
        var webhook = WebhookBox.Text.Trim();
        if (webhook.Length > 0 && !(Uri.TryCreate(webhook, UriKind.Absolute, out var u) && u.Scheme == Uri.UriSchemeHttps)) { Say(Loc.T("Ui_SaveJobBadWebhook")); return; }
        var replaced = _notificationsOnly ? null : SavedJobStore.Find(name);
        if (replaced != null
            && MessageBox.Show(this, Loc.T("Ui_SaveJobReplace", name), Title, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
            return;
        Job.Name = name;
        if (webhook.Length > 0 || !Job.IsWebhookUnreadable) Job.NotifyWebhookUrl = webhook;   // an address only another PC can read is kept
        Job.NotifyEmail = EmailBox.Text.Trim();
        Job.NotifyOnlyOnProblems = OnlyProblemsBox.IsChecked == true;
        Job.NotifyWithDetails = DetailsBox.IsChecked == true;
        if (replaced != null) Job.KeepNotificationsOf(replaced);
        DialogResult = true;
    }

    private void WebhookHelp_Click(object sender, RoutedEventArgs e)
    {
        const string url = "https://github.com/sregan1/SharePoint-Smart-Copy/blob/main/USER-GUIDE.md#getting-a-teams-or-slack-webhook-address";
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(url) { UseShellExecute = true }); }
        catch (System.ComponentModel.Win32Exception ex) { Say(ex.Message); }
    }

    private void Say(string text) { ProblemText.Text = text; ProblemText.Visibility = Visibility.Visible; }
    private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
