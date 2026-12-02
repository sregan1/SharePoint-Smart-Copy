using System.Collections.Concurrent;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// Enhanced REST copies a file by uploading it (and, with versions, uploading each version in turn). In a library with minor versions every
// upload is saved as a draft (0.1, 0.2...), so a published source file (1.0) arrived as an unpublished draft. After a file is copied, when the
// target library uses minor versions and the source file's current version is published, the target file is published too, so it ends published
// as the source is. A source that is itself a draft stays a draft. The version NUMBER can differ (a target file published once is 1.0).
public partial class SharePointService
{
    private readonly ConcurrentDictionary<string, bool> _minorVersionsByList = new(StringComparer.OrdinalIgnoreCase);

    // Returns a note to show on the file's row when it could not be published, or null.
    public async Task<string?> PublishTargetIfSourcePublishedAsync(string sourceDriveId, string sourceItemId, string targetDriveId, string targetItemId, CancellationToken ct = default)
    {
        try
        {
            var tgt = await GetSharePointIdsAsync(targetDriveId, targetItemId, ct);
            if (tgt == null) return null;
            var (siteUrl, listId, itemNo) = tgt.Value;
            var key = $"{siteUrl.TrimEnd('/')}|{listId}";
            if (!_minorVersionsByList.TryGetValue(key, out var minor))
            {
                var settings = await GetJsonAsync($"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=EnableMinorVersions", siteUrl, ct);
                minor = settings != null && settings.Value.TryGetProperty("EnableMinorVersions", out var em) && em.ValueKind == JsonValueKind.True;
                _minorVersionsByList[key] = minor;
            }
            if (!minor) return null;

            var src = await GetSharePointIdsAsync(sourceDriveId, sourceItemId, ct);
            if (src == null) return null;
            var srcFile = await GetJsonAsync($"{src.Value.siteUrl.TrimEnd('/')}/_api/web/lists('{src.Value.listId}')/items({src.Value.listItemId})/File?$select=MinorVersion", src.Value.siteUrl, ct);
            if (srcFile == null || !srcFile.Value.TryGetProperty("MinorVersion", out var sm) || sm.GetInt32() != 0) return null;   // the source is a draft: so is the copy

            var tgtFile = await GetJsonAsync($"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemNo})/File?$select=MinorVersion", siteUrl, ct);
            if (tgtFile == null || !tgtFile.Value.TryGetProperty("MinorVersion", out var tm) || tm.GetInt32() == 0) return null;   // already published

            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Post, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemNo})/File/publish(comment='')");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                r.Content = new StringContent("{}", System.Text.Encoding.UTF8, "application/json");
                return r;
            }, siteUrl, cancellationToken: ct);
            return resp.IsSuccessStatusCode ? null : Loc.T("Svc_PublishFailed", (int)resp.StatusCode);
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) when (ex is HttpRequestException or JsonException or InvalidOperationException) { return Loc.T("Svc_PublishFailed", ex.Message); }
    }

    private async Task<JsonElement?> GetJsonAsync(string url, string siteUrl, CancellationToken ct)
    {
        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Get, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            return r;
        }, siteUrl, cancellationToken: ct);
        if (!resp.IsSuccessStatusCode) return null;
        using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
        return doc.RootElement.Clone();
    }
}
