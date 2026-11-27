using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace SharePointSmartCopy.Forms;

// Thin wrapper over the unofficial forms.office.com/formapi endpoints. The API is undocumented and can change,
// so callers work with raw JSON and treat unexpected shapes as warnings, not crashes.
public sealed record FormSummary(string Id, string Title, string Type, DateTimeOffset? Modified);

public sealed class FormsApiClient
{
    // One client for the whole app: HttpClient is meant to be shared, and every dialog action creates a FormsApiClient.
    private static readonly HttpClient SharedHttp = new() { BaseAddress = new Uri("https://forms.office.com/") };
    private const int MaxAttempts = 4;

    private readonly HttpClient _http;
    private readonly Func<CancellationToken, bool, Task<string>> _tokenProvider;

    // The provider's bool is "force a fresh token" (set after a 401 so an expired token is replaced once).
    public FormsApiClient(Func<CancellationToken, bool, Task<string>> tokenProvider, HttpClient? http = null)
    {
        _tokenProvider = tokenProvider;
        _http = http ?? SharedHttp;
    }

    public async Task<JsonDocument> GetJsonAsync(string relativeUrl, CancellationToken ct = default)
    {
        var (status, body) = await SendRawAsync(HttpMethod.Get, relativeUrl, null, ct);
        return ParseOrThrow(status, body, HttpMethod.Get, relativeUrl);
    }

    public async Task<JsonDocument> PostJsonAsync(string relativeUrl, string jsonBody, CancellationToken ct = default)
    {
        var (status, body) = await SendRawAsync(HttpMethod.Post, relativeUrl, jsonBody, ct);
        return ParseOrThrow(status, body, HttpMethod.Post, relativeUrl);
    }

    // Reads every page of an OData collection ("value" arrays chained by @odata.nextLink).
    public async Task<List<System.Text.Json.Nodes.JsonObject>> GetAllPagesAsync(string relativeUrl, string what, CancellationToken ct = default)
    {
        var items = new List<System.Text.Json.Nodes.JsonObject>();
        string? url = relativeUrl;
        // A service that keeps returning the same next link would otherwise loop (and grow the list) forever.
        var seen = new HashSet<string>(StringComparer.Ordinal) { relativeUrl };
        while (url is not null)
        {
            var (status, body) = await SendRawAsync(HttpMethod.Get, url, null, ct);
            if (status != 200)
                throw new HttpRequestException($"{what} failed: {status} {(body.Length > 300 ? body[..300] : body)}", null, (System.Net.HttpStatusCode)status);
            var page = System.Text.Json.Nodes.JsonNode.Parse(body)!.AsObject();
            foreach (var f in page["value"]?.AsArray() ?? [])
                if (f is System.Text.Json.Nodes.JsonObject o) items.Add(o);
            url = page["@odata.nextLink"]?.GetValue<string>();
            if (url is not null && _http.BaseAddress is { } b && url.StartsWith(b.ToString(), StringComparison.OrdinalIgnoreCase))
                url = url[b.ToString().Length..];
            if (url is not null && !seen.Add(url)) break;
        }
        return items;
    }

    // The title of one form by its ID, or null when it cannot be read (no access, deleted, or an unexpected answer). The
    // list below holds only the account's own forms, so this is how the title of a form shared with the account is found.
    public async Task<string?> GetFormTitleAsync(string formId, CancellationToken ct = default)
    {
        var (status, body) = await SendRawAsync(HttpMethod.Get, $"formapi/api/forms('{formId}')", null, ct);
        if (status != 200) return null;
        try { return System.Text.Json.Nodes.JsonNode.Parse(body)?["title"]?.GetValue<string>(); }
        catch (JsonException) { return null; }
        catch (InvalidOperationException) { return null; }
    }

    // The signed-in user's own forms (not group-owned ones, not forms shared with them), newest first as the
    // service returns them. Soft-deleted entries (recycle bin / API-created drafts) are skipped.
    public async Task<List<FormSummary>> ListFormsAsync(CancellationToken ct = default)
    {
        var forms = new List<FormSummary>();
        foreach (var o in await GetAllPagesAsync("formapi/api/forms", "Listing forms", ct))
        {
            // One entry the service describes in an unexpected way (a flag that is not a number, no id) is skipped on its own;
            // it must not make the whole list fail.
            try
            {
                if (o["softDeleted"] is JsonValue sd && sd.TryGetValue<int>(out var deleted) && deleted > 0) continue;
                if (o["id"] is not JsonValue idv || !idv.TryGetValue<string>(out var id) || string.IsNullOrEmpty(id)) continue;
                DateTimeOffset? modified = o["modifiedDate"] is JsonValue mv && mv.TryGetValue<string>(out var ms) && DateTimeOffset.TryParse(ms, out var m) ? m : null;
                forms.Add(new FormSummary(
                    id,
                    o["title"] is JsonValue tv && tv.TryGetValue<string>(out var title) ? title : "",
                    o["type"] is JsonValue yv && yv.TryGetValue<string>(out var type) ? type : "form",
                    modified));
            }
            catch (Exception ex) when (ex is InvalidOperationException or FormatException) { /* skipped */ }
        }
        return forms;
    }

    // Downloads a file (an image) from an absolute address WITHOUT the Forms token: that token is for forms.office.com, and the
    // image store (hive.forms.usercontent.microsoft) is a different host. Returns status 0 when the request itself failed.
    public async Task<(int Status, byte[]? Bytes, string? ContentType)> DownloadAnonymousAsync(string absoluteUrl, CancellationToken ct = default)
    {
        try
        {
            using var resp = await SharedHttp.GetAsync(absoluteUrl, ct);
            var bytes = resp.IsSuccessStatusCode ? await resp.Content.ReadAsByteArrayAsync(ct) : null;
            return ((int)resp.StatusCode, bytes, resp.Content.Headers.ContentType?.MediaType);
        }
        catch (HttpRequestException) { return (0, null, null); }
        // A timeout surfaces as a cancellation although the user did not cancel: report it like any failed download.
        catch (OperationCanceledException) when (!ct.IsCancellationRequested) { return (0, null, null); }
        // A resource URL that is not http(s) (a file: or data: URL in the source form) can't be downloaded.
        catch (NotSupportedException) { return (0, null, null); }
        catch (InvalidOperationException) { return (0, null, null); }
    }

    // Sends a file (an image) as the raw request body, the way the Forms web app does: the file's type as Content-Type and a
    // Content-Disposition header naming it. One retry with a fresh token after a 401. Never throws on HTTP errors.
    public async Task<(int Status, string Body)> SendBytesAsync(HttpMethod method, string relativeUrl, byte[] content, string contentType, string contentDisposition, CancellationToken ct = default)
    {
        var forceToken = false;
        for (var attempt = 1; ; attempt++)
        {
            using var req = new HttpRequestMessage(method, relativeUrl);
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await _tokenProvider(ct, forceToken));
            req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            req.Content = new ByteArrayContent(content);
            req.Content.Headers.ContentType = new MediaTypeHeaderValue(contentType);
            req.Content.Headers.TryAddWithoutValidation("Content-Disposition", contentDisposition);
            HttpResponseMessage resp;
            string body;
            try
            {
                resp = await _http.SendAsync(req, ct);
                body = await resp.Content.ReadAsStringAsync(ct);
            }
            // The HttpClient timeout also surfaces as a cancellation; the user did not cancel, so report it as a failed request.
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { return (408, Localization.Loc.T("Forms_ErrTimeout")); }
            using var respScope = resp;
            var status = (int)resp.StatusCode;
            if (status == 401 && attempt == 1) { forceToken = true; continue; }
            // Throttling and transient server errors, as SendRawAsync does: a brief throttle must not turn into a lost image. (A PUT of an
            // image can be repeated; a POST is only retried on 429.)
            if ((status == 429 || (method != HttpMethod.Post && status is 502 or 503 or 504)) && attempt < MaxAttempts)
            {
                await Task.Delay(RetryDelay(resp, attempt), ct);
                continue;
            }
            return (status, body);
        }
    }

    // Any method; never throws on HTTP errors, returns status and raw body. Throttling (429), transient server
    // errors (502/503/504) and an expired token (401, retried once with a fresh token) are retried here, so a
    // bulk copy doesn't turn a brief throttle into a lost question or setting.
    public async Task<(int Status, string Body)> SendRawAsync(HttpMethod method, string relativeUrl, string? jsonBody = null, CancellationToken ct = default)
    {
        var refreshed = false;
        var forceToken = false;
        for (var attempt = 1; ; attempt++)
        {
            using var req = new HttpRequestMessage(method, relativeUrl);
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await _tokenProvider(ct, forceToken));
            req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            if (jsonBody != null) req.Content = new StringContent(jsonBody, System.Text.Encoding.UTF8, "application/json");
            forceToken = false;

            HttpResponseMessage resp;
            string body;
            try
            {
                resp = await _http.SendAsync(req, ct);
                body = await resp.Content.ReadAsStringAsync(ct);
            }
            // The HttpClient timeout also surfaces as a cancellation; the user did not cancel, so report it as a failed
            // request (the caller turns that into a warning or one failed form) instead of ending the whole batch.
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { return (408, Localization.Loc.T("Forms_ErrTimeout")); }
            using var respScope = resp;
            var status = (int)resp.StatusCode;

            if (status == 401 && !refreshed)
            {
                refreshed = true;
                forceToken = true;
                continue;
            }
            // A POST is only retried on 429 (the request was not processed). After a 502/503/504 the server may already have
            // created the form or question, and a second POST would duplicate it (or fail as a conflict on the same ID).
            var retriable = status == 429 || (method != HttpMethod.Post && status is 502 or 503 or 504);
            if (retriable && attempt < MaxAttempts)
            {
                await Task.Delay(RetryDelay(resp, attempt), ct);
                continue;
            }
            return (status, body);
        }
    }

    // How long to wait before a retry: the server's Retry-After (a delta or a date), else 2^attempt seconds, never more than a minute.
    private static TimeSpan RetryDelay(HttpResponseMessage resp, int attempt)
    {
        var delay = resp.Headers.RetryAfter?.Delta
            ?? (resp.Headers.RetryAfter?.Date is { } when ? when - DateTimeOffset.UtcNow : (TimeSpan?)null)
            ?? TimeSpan.FromSeconds(Math.Pow(2, attempt));
        return delay < TimeSpan.Zero ? TimeSpan.Zero : delay > TimeSpan.FromSeconds(60) ? TimeSpan.FromSeconds(60) : delay;
    }

    private static JsonDocument ParseOrThrow(int status, string body, HttpMethod method, string url)
    {
        if (status is < 200 or >= 300)
            throw new HttpRequestException($"{status} for {method} {url}: {body}", null, (System.Net.HttpStatusCode)status);
        return JsonDocument.Parse(string.IsNullOrWhiteSpace(body) ? "{}" : body);
    }
}
