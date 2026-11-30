using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;

namespace SharePointSmartCopy.Services;

public partial class SharePointService
{
    // The storage a site collection uses, in bytes (the number the SharePoint admin center shows), or null when it cannot be read
    // (the account may not be allowed to see it). Shown beside each site in the Site-scope picker.
    public async Task<long?> GetSiteStorageBytesAsync(string siteUrl, CancellationToken ct = default)
    {
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/site/usage");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            if (!doc.RootElement.TryGetProperty("Storage", out var st)) return null;
            return st.ValueKind == JsonValueKind.Number ? st.GetInt64()
                 : long.TryParse(st.GetString(), out var n) ? n : null;
        }
        catch (Exception ex) when (ex is HttpRequestException or JsonException or OperationCanceledException) { return null; }
    }
}
