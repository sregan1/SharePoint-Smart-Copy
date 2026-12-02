using System.Windows;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy.Dialogs;

// "Save as job": names the wizard's current setup and says who to tell when an unattended run ends. ShowDialog() == true: Job holds the result
// (a job with the same name is replaced after the user agrees).
public partial class SaveJobDialog : Window
{
    public SavedJob Job { get; }

    public SaveJobDialog(SavedJob job)
    {
        InitializeComponent();
        Job = job;
        SummaryText.Text = Loc.T("Ui_SaveJobSummary", MainViewModel.DescribeJob(job));
        NameBox.Text = job.Name;
        WebhookBox.Text = job.NotifyWebhookUrl;
        EmailBox.Text = job.NotifyEmail;
        OnlyProblemsBox.IsChecked = job.NotifyOnlyOnProblems;
        Loaded += (_, _) => { NameBox.Focus(); NameBox.SelectAll(); };
    }

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        var name = NameBox.Text.Trim();
        if (name.Length == 0) { Say(Loc.T("Ui_SaveJobNeedName")); return; }
        var webhook = WebhookBox.Text.Trim();
        if (webhook.Length > 0 && !(Uri.TryCreate(webhook, UriKind.Absolute, out var u) && u.Scheme == Uri.UriSchemeHttps)) { Say(Loc.T("Ui_SaveJobBadWebhook")); return; }
        if (SavedJobStore.Find(name) != null
            && MessageBox.Show(this, Loc.T("Ui_SaveJobReplace", name), Title, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
            return;
        Job.Name = name;
        Job.NotifyWebhookUrl = webhook;
        Job.NotifyEmail = EmailBox.Text.Trim();
        Job.NotifyOnlyOnProblems = OnlyProblemsBox.IsChecked == true;
        DialogResult = true;
    }

    private void Say(string text) { ProblemText.Text = text; ProblemText.Visibility = Visibility.Visible; }
    private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
