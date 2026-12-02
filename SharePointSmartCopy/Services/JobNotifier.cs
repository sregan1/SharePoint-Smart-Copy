using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy.Services;

// Tells someone how an unattended run went: a Microsoft Teams or Slack incoming webhook (nothing to register) and/or an email sent from the
// signed-in account with Microsoft Graph (the optional delegated permission Mail.Send). A failed notification never fails the run: it is
// reported to the caller as text.
public static class JobNotifier
{
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(30) };

    public static string Title(SavedJob job, SavedJobRunSummary s) =>
        !s.Ran ? Loc.T("Job_NotifyCouldNotRun", job.Name)
        : s.Clean ? Loc.T("Job_NotifyClean", job.Name)
        : Loc.T("Job_NotifyProblems", job.Name);

    public static string Body(SavedJob job, SavedJobRunSummary s) =>
        !s.Ran
            ? Loc.T("Job_NotifyBodyNotRun", SavedJobText(job), s.Problem ?? string.Empty)
            : Loc.T("Job_NotifyBody", SavedJobText(job), s.Success, s.Failed, s.Skipped, s.Cancelled, Math.Round(s.Duration.TotalMinutes, 1));

    private static string SavedJobText(SavedJob job) => MainViewModel.DescribeJob(job);

    // Returns null when everything asked for was sent, else a short description of what could not be sent.
    public static async Task<string?> NotifyAsync(SavedJob job, SavedJobRunSummary summary, AuthService? graphAuth)
    {
        if (job.NotifyOnlyOnProblems && summary.Clean) return null;
        var problems = new List<string>();
        var title = Title(job, summary);
        var body  = Body(job, summary);

        if (!string.IsNullOrWhiteSpace(job.NotifyWebhookUrl))
        {
            try { await PostWebhookAsync(job.NotifyWebhookUrl.Trim(), title, body); }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or UriFormatException) { problems.Add(Loc.T("Job_NotifyWebhookFailed", ex.Message)); }
        }
        if (!string.IsNullOrWhiteSpace(job.NotifyEmail) && graphAuth is { IsAppOnly: true }) problems.Add(Loc.T("Job_NotifyMailNeedsPerson"));
        else if (!string.IsNullOrWhiteSpace(job.NotifyEmail) && graphAuth != null)
        {
            try { await SendMailAsync(graphAuth, job.NotifyEmail.Trim(), title, body); }
            catch (Exception ex) { problems.Add(Loc.T("Job_NotifyMailFailed", ex.Message)); }
        }
        return problems.Count == 0 ? null : string.Join(" ", problems);
    }

    private static async Task PostWebhookAsync(string url, string title, string body)
    {
        // Slack takes a plain message; Teams (Workflows and the older connectors) takes an Adaptive Card in an attachment.
        object payload = url.Contains("slack.com", StringComparison.OrdinalIgnoreCase)
            ? new { text = $"*{title}*\n{body}" }
            : new
            {
                type = "message",
                attachments = new[]
                {
                    new
                    {
                        contentType = "application/vnd.microsoft.card.adaptive",
                        content = new Dictionary<string, object>
                        {
                            ["$schema"] = "http://adaptivecards.io/schemas/adaptive-card.json",
                            ["type"] = "AdaptiveCard",
                            ["version"] = "1.4",
                            ["body"] = new object[]
                            {
                                new { type = "TextBlock", text = title, weight = "Bolder", size = "Medium", wrap = true },
                                new { type = "TextBlock", text = body, wrap = true },
                            },
                        },
                    },
                },
            };
        using var resp = await Http.PostAsync(url, new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json"));
        resp.EnsureSuccessStatusCode();
    }

    private static async Task SendMailAsync(AuthService auth, string to, string title, string body)
    {
        var token = await auth.GetGraphTokenAsync(["Mail.Send"]);
        var message = new
        {
            message = new
            {
                subject = title,
                body = new { contentType = "Text", content = body },
                toRecipients = new[] { new { emailAddress = new { address = to } } },
            },
            saveToSentItems = false,
        };
        using var req = new HttpRequestMessage(HttpMethod.Post, "https://graph.microsoft.com/v1.0/me/sendMail")
        {
            Content = new StringContent(JsonSerializer.Serialize(message), Encoding.UTF8, "application/json"),
        };
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var resp = await Http.SendAsync(req);
        if (!resp.IsSuccessStatusCode)
            throw new HttpRequestException($"{(int)resp.StatusCode} {await resp.Content.ReadAsStringAsync()}");
    }
}
