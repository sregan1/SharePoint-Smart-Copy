using System.IO;
using System.IO.Compression;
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
    // How many failed items a message names, and the largest attachment: Microsoft Graph takes 4 MB per request, and encoding adds a third.
    public const int MostFailures = 10;
    private const int MostAttachmentBytes = 2_800_000;

    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(30) };

    public static string Title(SavedJob job, SavedJobRunSummary s) =>
        !s.Ran ? Loc.T("Job_NotifyCouldNotRun", job.Name)
        : s.Clean ? Loc.T("Job_NotifyClean", job.Name)
        : Loc.T("Job_NotifyProblems", job.Name);

    public static string Body(SavedJob job, SavedJobRunSummary s) =>
        !s.Ran
            ? Loc.T("Job_NotifyBodyNotRun", SavedJobText(job), s.Problem ?? string.Empty) + string.Concat(s.Notes.Select(n => "\n" + n))
            : Loc.T("Job_NotifyBody", SavedJobText(job), s.Success, s.Failed, s.Skipped, s.Cancelled, Math.Round(s.Duration.TotalMinutes, 1))
              + (s.Problem == null ? string.Empty : "\n" + s.Problem)
              + string.Concat(s.Notes.Select(n => "\n" + n))
              + (job.NotifyWithDetails && s.FirstFailures.Count > 0
                  ? "\n\n" + Loc.T("Job_NotifyFailures", s.Failed) + string.Concat(s.FirstFailures.Select(f => "\n- " + (f.Length > 300 ? f[..300] + "..." : f)))
                    + (s.Failed > s.FirstFailures.Count ? "\n" + Loc.T("Job_NotifyMoreFailures", s.Failed - s.FirstFailures.Count) : string.Empty)
                  : string.Empty);

    private static string SavedJobText(SavedJob job) => MainViewModel.DescribeJob(job);

    // Returns null when everything asked for was sent, else a short description of what could not be sent.
    public static async Task<string?> NotifyAsync(SavedJob job, SavedJobRunSummary summary, AuthService? graphAuth, bool certificateNews = false)
    {
        if (job.NotifyOnlyOnProblems && summary.Clean && !certificateNews) return null;
        var problems = new List<string>();
        var title = Title(job, summary);
        var body  = Body(job, summary);

        if (job.IsWebhookUnreadable) problems.Add(Loc.T("Job_NotifyWebhookUnreadable"));
        if (!string.IsNullOrWhiteSpace(job.NotifyWebhookUrl))
        {
            try { await PostWebhookAsync(job.NotifyWebhookUrl.Trim(), title, body); }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or UriFormatException) { problems.Add(Loc.T("Job_NotifyWebhookFailed", ex.Message)); }
        }
        if (!string.IsNullOrWhiteSpace(job.NotifyEmail) && graphAuth is { IsAppOnly: true }) problems.Add(Loc.T("Job_NotifyMailNeedsPerson"));
        else if (!string.IsNullOrWhiteSpace(job.NotifyEmail) && graphAuth != null)
        {
            try
            {
                (string Name, byte[] Content)? report = null;
                if (job.NotifyWithDetails && summary.ReportId.Length > 0)
                {
                    report = await Task.Run(() => ReportFile(summary.ReportId));
                    if (report == null) body += "\n\n" + Loc.T("Job_NotifyReportNotAttached", Environment.MachineName);
                }
                await SendMailAsync(graphAuth, job.NotifyEmail.Trim(), title, body, report);
            }
            catch (Exception ex) { problems.Add(Loc.T("Job_NotifyMailFailed", ex.Message)); }
        }
        return problems.Count == 0 ? null : string.Join(" ", problems);
    }

    // The run's report as the CSV that History exports, zipped when it is large. Null when it cannot be read or is too large even then.
    private static (string Name, byte[] Content)? ReportFile(string id)
    {
        if (ReportHistoryService.LoadFull(id) is not { } report) return null;
        var csv = CsvReportExport.ReportBytes(report);
        if (csv.Length <= 1_000_000) return ($"CopyReport_{id}.csv", csv);
        using var packed = new MemoryStream();
        using (var zip = new ZipArchive(packed, ZipArchiveMode.Create, leaveOpen: true))
        using (var entry = zip.CreateEntry($"CopyReport_{id}.csv", CompressionLevel.Optimal).Open())
            entry.Write(csv);
        return packed.Length <= MostAttachmentBytes ? ($"CopyReport_{id}.zip", packed.ToArray()) : null;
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

    private static async Task SendMailAsync(AuthService auth, string to, string title, string body, (string Name, byte[] Content)? attachment)
    {
        var token = await auth.GetGraphTokenAsync(["Mail.Send"]);
        var people = to.Split([';', ',', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Distinct(StringComparer.OrdinalIgnoreCase)
            .Select(address => new { emailAddress = new { address } }).ToArray();
        var message = new
        {
            message = new
            {
                subject = title,
                body = new { contentType = "Text", content = body },
                toRecipients = people,
                attachments = attachment is not { } file ? [] : new[]
                {
                    new Dictionary<string, string>
                    {
                        ["@odata.type"]  = "#microsoft.graph.fileAttachment",
                        ["name"]         = file.Name,
                        ["contentType"]  = file.Name.EndsWith(".zip", StringComparison.Ordinal) ? "application/zip" : "text/csv",
                        ["contentBytes"] = Convert.ToBase64String(file.Content),
                    },
                },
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
