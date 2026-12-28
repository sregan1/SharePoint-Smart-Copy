using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// "Also copy logo and hub" (Site scope, opt-in): the site's logo and its hub association.
//   - Logo: the source's logo image is downloaded and stored in the target's Site Assets, then set as the target's logo (and as the Microsoft 365
//     group's picture when the target is group-connected).
//   - Hub: the target joins the same hub site. Only within one tenant (a hub id means nothing in another tenant); needs a SharePoint administrator.
// Every step reports on its own, so one refusal does not stop the others. The site theme is not copied: SharePoint offers no read of a site's
// current theme.
public sealed class SiteAppearanceService(SharePointService sp)
{
    public sealed record Outcome(int Applied, List<string> Left, List<string> Failed);

    public async Task<Outcome> CopyAsync(string sourceUrl, string targetUrl, CancellationToken ct)
    {
        var left = new List<string>();
        var failed = new List<string>();
        var applied = 0;

        try { if (await CopyLogoAsync(sourceUrl, targetUrl, left, failed, ct)) applied++; }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { failed.Add(Loc.T("Look_LogoFailed", ex.Message)); }

        try { if (await JoinHubAsync(sourceUrl, targetUrl, left, failed, ct)) applied++; }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { failed.Add(Loc.T("Look_HubFailed", ex.Message)); }

        return new Outcome(applied, left, failed);
    }

    private async Task<bool> CopyLogoAsync(string sourceUrl, string targetUrl, List<string> left, List<string> failed, CancellationToken ct)
    {
        var web = await GetJsonAsync(sourceUrl, "web?$select=SiteLogoUrl", ct);
        var logo = web != null && web.Value.TryGetProperty("SiteLogoUrl", out var l) && l.ValueKind == JsonValueKind.String ? l.GetString() : null;
        // empty, or SharePoint's built-in default image (it lives under /_layouts): nothing to copy
        if (string.IsNullOrWhiteSpace(logo) || logo.Contains("/_layouts/", StringComparison.OrdinalIgnoreCase)) { left.Add(Loc.T("Look_NoLogo")); return false; }

        byte[] bytes;
        string contentType, ext;
        if (logo.Contains("GetGroupImage", StringComparison.OrdinalIgnoreCase))
        {
            // A group-connected site's logo is its Microsoft 365 group's picture: SharePoint's own address for it does not accept our token,
            // so it is read from Microsoft Graph.
            var srcSite = await GetJsonAsync(sourceUrl, "site?$select=GroupId", ct);
            if (srcSite == null || !srcSite.Value.TryGetProperty("GroupId", out var sg) || !Guid.TryParse(sg.GetString(), out var srcGroup) || srcGroup == Guid.Empty)
            { failed.Add(Loc.T("Look_LogoFailed", "no group")); return false; }
            try
            {
                using var photo = await sp.GraphClient.Groups[srcGroup.ToString()].Photo.Content.GetAsync(cancellationToken: ct);
                if (photo == null) { left.Add(Loc.T("Look_NoLogo")); return false; }
                using var buffer = new MemoryStream();
                await photo.CopyToAsync(buffer, ct);
                bytes = buffer.ToArray();
            }
            catch (Microsoft.Graph.Models.ODataErrors.ODataError e) when (e.ResponseStatusCode == 404) { left.Add(Loc.T("Look_NoLogo")); return false; }
            if (bytes.Length == 0) { left.Add(Loc.T("Look_NoLogo")); return false; }
            contentType = "image/jpeg"; ext = ".jpg";
        }
        else
        {
            if (!Uri.TryCreate(logo, UriKind.Absolute, out var logoUri) && !Uri.TryCreate(new Uri(sourceUrl.TrimEnd('/') + "/"), logo, out logoUri))
            { failed.Add(Loc.T("Look_LogoFailed", logo)); return false; }
            int status;
            (status, bytes, contentType) = await GetBytesAsync(sourceUrl, logoUri.ToString(), ct);
            if (status is < 200 or >= 300 || bytes.Length == 0) { failed.Add(Loc.T("Look_LogoFailed", $"HTTP {status}")); return false; }
            ext = Path.GetExtension(logoUri.AbsolutePath);
            if (string.IsNullOrEmpty(ext)) ext = contentType.Contains("svg", StringComparison.OrdinalIgnoreCase) ? ".svg" : contentType.Contains("png", StringComparison.OrdinalIgnoreCase) ? ".png" : ".jpg";
        }
        var fileName = "sitelogo" + ext;
        var targetRel = new Uri(targetUrl.TrimEnd('/')).AbsolutePath.TrimEnd('/');

        // a group-connected target shows the group's picture as its logo: set that first
        var groupPhotoSet = false;
        try
        {
            var site = await GetJsonAsync(targetUrl, "site?$select=GroupId", ct);
            if (site != null && site.Value.TryGetProperty("GroupId", out var g) && Guid.TryParse(g.GetString(), out var gid) && gid != Guid.Empty)
            {
                using var ms = new MemoryStream(bytes);
                await sp.GraphClient.Groups[gid.ToString()].Photo.Content.PutAsync(ms, cancellationToken: ct);
                groupPhotoSet = true;
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { left.Add(Loc.T("Look_GroupPhotoLeft", ex.Message)); }

        string? stored = null;
        foreach (var folder in new[] { "SiteAssets", "Shared Documents" })
        {
            var folderRel = $"{targetRel}/{folder}";
            var path = $"web/GetFolderByServerRelativePath(decodedurl='{Esc(folderRel)}')/files/add(overwrite=true,url='{Esc(fileName)}')";
            var (st, _) = await SendAsync(targetUrl, HttpMethod.Post, path, bytes, "application/octet-stream", ct);
            if (st is >= 200 and < 300) { stored = $"{folderRel}/{fileName}"; break; }
        }
        if (stored == null) { if (!groupPhotoSet) failed.Add(Loc.T("Look_LogoNotStored")); return groupPhotoSet; }

        var (s1, t1) = await SendAsync(targetUrl, HttpMethod.Post, "web", Encoding.UTF8.GetBytes(JsonSerializer.Serialize(new { SiteLogoUrl = stored })), "application/json", ct, merge: true);
        var ok = s1 is >= 200 and < 300;
        if (!ok)
        {
            // the site icon service, which the SharePoint UI itself uses
            var body = JsonSerializer.Serialize(new { relativeLogoUrl = stored, type = "0", aspect = "1" });
            var (s2, t2) = await SendAsync(targetUrl, HttpMethod.Post, "siteiconmanager/setsitelogo", Encoding.UTF8.GetBytes(body), "application/json", ct);
            ok = s2 is >= 200 and < 300;
            if (!ok && !groupPhotoSet) failed.Add(Loc.T("Look_LogoFailed", $"HTTP {s1}/{s2}: {Short(t2.Length > 0 ? t2 : t1)}"));
        }
        return ok || groupPhotoSet;
    }

    private async Task<bool> JoinHubAsync(string sourceUrl, string targetUrl, List<string> left, List<string> failed, CancellationToken ct)
    {
        var site = await GetJsonAsync(sourceUrl, "site?$select=HubSiteId,IsHubSite", ct);
        if (site == null || !site.Value.TryGetProperty("HubSiteId", out var h) || !Guid.TryParse(h.GetString(), out var hubId) || hubId == Guid.Empty)
        { left.Add(Loc.T("Look_NoHub")); return false; }
        // a hub site is joined to itself: that is not a hub to join
        if (site.Value.TryGetProperty("IsHubSite", out var ih) && ih.ValueKind == JsonValueKind.True) { left.Add(Loc.T("Look_SourceIsHub")); return false; }
        if (!new Uri(sourceUrl).Host.Equals(new Uri(targetUrl).Host, StringComparison.OrdinalIgnoreCase)) { left.Add(Loc.T("Look_HubOtherTenant")); return false; }

        var (status, text) = await SendAsync(targetUrl, HttpMethod.Post, $"site/JoinHubSite('{hubId}')", [], "application/json", ct);
        if (status is >= 200 and < 300) return true;
        failed.Add(Loc.T("Look_HubFailed", $"HTTP {status}: {Short(text)}"));
        return false;
    }

    private static string Esc(string s) => s.Replace("'", "''");
    private static string Short(string t) => t.Length <= 140 ? t : t[..140] + "...";

    private async Task<JsonElement?> GetJsonAsync(string siteUrl, string path, CancellationToken ct)
    {
        var (status, text) = await SendAsync(siteUrl, HttpMethod.Get, path, null, null, ct);
        if (status is < 200 or >= 300) return null;
        try { using var doc = JsonDocument.Parse(text); return doc.RootElement.Clone(); }
        catch (JsonException) { return null; }
    }

    private async Task<(int Status, string Text)> SendAsync(string siteUrl, HttpMethod method, string path, byte[]? body, string? contentType, CancellationToken ct, bool merge = false)
    {
        try
        {
            using var resp = await sp.SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(method, $"{siteUrl.TrimEnd('/')}/_api/{path}");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                if (merge) { r.Headers.Add("X-HTTP-Method", "MERGE"); r.Headers.Add("IF-MATCH", "*"); }
                if (body != null) { r.Content = new ByteArrayContent(body); r.Content.Headers.ContentType = new MediaTypeHeaderValue(contentType ?? "application/json"); }
                return r;
            }, siteUrl, cancellationToken: ct);
            return ((int)resp.StatusCode, await resp.Content.ReadAsStringAsync(ct));
        }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException) { return (0, ex.Message); }
    }

    // For a logo kept outside the source tenant (a CDN or a public website): no sign-in is attached, ever.
    private static readonly HttpClient PublicHttp = new() { Timeout = TimeSpan.FromSeconds(60) };

    private async Task<(int Status, byte[] Bytes, string ContentType)> GetBytesAsync(string siteUrl, string absoluteUrl, CancellationToken ct)
    {
        try
        {
            // The address comes from the site's own settings, so it can point anywhere. Our SharePoint token is good for the whole
            // tenant: it goes only to the source site's own host, over https.
            var address = new Uri(absoluteUrl);
            if (address.Scheme != Uri.UriSchemeHttps) return (0, [], string.Empty);
            if (!string.Equals(address.Host, new Uri(siteUrl).Host, StringComparison.OrdinalIgnoreCase))
            {
                using var pub = await PublicHttp.GetAsync(address, ct);
                return ((int)pub.StatusCode, await pub.Content.ReadAsByteArrayAsync(ct), pub.Content.Headers.ContentType?.MediaType ?? string.Empty);
            }
            using var resp = await sp.SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, absoluteUrl);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                return r;
            }, siteUrl, cancellationToken: ct);
            return ((int)resp.StatusCode, await resp.Content.ReadAsByteArrayAsync(ct), resp.Content.Headers.ContentType?.MediaType ?? string.Empty);
        }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException || (ex is OperationCanceledException && !ct.IsCancellationRequested))
        { return (0, [], ex.Message); }
    }
}
