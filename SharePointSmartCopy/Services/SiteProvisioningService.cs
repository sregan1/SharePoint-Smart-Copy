using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Graph.Models;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// "Create this site": makes a missing target site from the source, so a site copy no longer needs the target to exist first. What it carries from
// the source: title, description, language, the kind of site (a group-connected Microsoft 365 site, a communication site, a team site without a
// group, or a subsite) and, for a group-connected site, whether the group is public or private. It does NOT copy the logo, theme, regional settings
// (time zone and calendar cannot be set afterwards), hub association or site design: the site copy that follows brings the content and structure.
// Needs the right to create sites (the tenant's "users can create sites" setting, or an administrator); a group-connected site also needs the
// Microsoft Graph delegated permission Group.ReadWrite.All.
public sealed class SiteProvisioningService(SharePointService sp)
{
    public sealed record SourceInfo(string Title, string Description, string WebTemplate, int Language, string? GroupId, string? Visibility);
    public sealed record Result(bool Created, string? Url, string? Problem);

    // Kinds of target the address can mean.
    private static bool IsSiteCollectionPath(string path) =>
        path.TrimStart('/').Split('/', StringSplitOptions.RemoveEmptyEntries) is { Length: 2 } parts && parts[0] is "sites" or "teams";

    public async Task<SourceInfo> ReadSourceAsync(string sourceUrl, CancellationToken ct)
    {
        var web = await GetJsonAsync(sourceUrl, "web?$select=Title,Description,WebTemplate,Configuration,Language", ct)
                  ?? throw new InvalidOperationException(Loc.T("Prov_SourceNotRead"));
        var site = await GetJsonAsync(sourceUrl, "site?$select=GroupId", ct);
        string S(string name) => web.TryGetProperty(name, out var v) ? v.ToString() : string.Empty;
        var template = S("WebTemplate");
        var config = S("Configuration");
        var full = string.IsNullOrEmpty(template) ? "STS#3" : (template.Contains('#') ? template : $"{template}#{(string.IsNullOrEmpty(config) ? "0" : config)}");
        string? groupId = null;
        if (site != null && site.Value.TryGetProperty("GroupId", out var g) && g.ValueKind == JsonValueKind.String
            && Guid.TryParse(g.GetString(), out var gid) && gid != Guid.Empty) groupId = gid.ToString();
        string? visibility = null;
        if (groupId != null)
        {
            try { visibility = (await sp.GraphClient.Groups[groupId].GetAsync(cfg => cfg.QueryParameters.Select = ["visibility"], ct))?.Visibility; }
            catch (Exception ex) when (ex is not OperationCanceledException) { /* not readable: the new group is private */ }
        }
        return new SourceInfo(S("Title"), S("Description"), full, int.TryParse(S("Language"), out var lcid) && lcid > 0 ? lcid : 1033, groupId, visibility);
    }

    public async Task<Result> CreateAsync(SourceInfo info, string targetUrl, IProgress<string>? progress, CancellationToken ct)
    {
        if (!Uri.TryCreate(targetUrl, UriKind.Absolute, out var uri)) return new Result(false, null, Loc.T("Prov_BadAddress", targetUrl));
        var path = uri.AbsolutePath.TrimEnd('/');
        var name = path.Split('/', StringSplitOptions.RemoveEmptyEntries).LastOrDefault() ?? string.Empty;
        if (name.Length == 0) return new Result(false, null, Loc.T("Prov_BadAddress", targetUrl));
        var rootUrl = $"{uri.Scheme}://{uri.Host}";
        try
        {
            if (!IsSiteCollectionPath(path)) return await CreateSubsiteAsync(info, rootUrl, path, name, targetUrl, progress, ct);
            return info.GroupId != null
                ? await CreateGroupSiteAsync(info, rootUrl, name, targetUrl, progress, ct)
                : await CreateSiteCollectionAsync(info, rootUrl, targetUrl, progress, ct);
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { return new Result(false, null, ex.Message); }
    }

    // A subsite: the parent is the address without its last segment.
    private async Task<Result> CreateSubsiteAsync(SourceInfo info, string rootUrl, string path, string name, string targetUrl, IProgress<string>? progress, CancellationToken ct)
    {
        var parent = rootUrl + path[..path.LastIndexOf('/')];
        progress?.Report(Loc.T("Prov_CreatingSubsite", targetUrl));
        var body = JsonSerializer.Serialize(new
        {
            parameters = new
            {
                Url = name, Title = string.IsNullOrWhiteSpace(info.Title) ? name : info.Title, Description = info.Description, Language = info.Language,
                WebTemplate = info.WebTemplate.StartsWith("GROUP", StringComparison.OrdinalIgnoreCase) ? "STS#3" : info.WebTemplate, UseSamePermissionsAsParentSite = true,
            }
        });
        var (status, text) = await PostAsync(parent, "web/webs/add", body, verbose: false, ct);
        if (status is >= 200 and < 300) return new Result(true, targetUrl, null);
        return new Result(false, null, Loc.T("Prov_SubsiteFailed", status, Extract(text)));
    }

    // A communication or team site that is not connected to a group, through the site creation service.
    private async Task<Result> CreateSiteCollectionAsync(SourceInfo info, string rootUrl, string targetUrl, IProgress<string>? progress, CancellationToken ct)
    {
        progress?.Report(Loc.T("Prov_CreatingSite", targetUrl));
        var owner = await CurrentLoginAsync(rootUrl, ct);
        var template = info.WebTemplate.StartsWith("SITEPAGEPUBLISHING", StringComparison.OrdinalIgnoreCase) ? "SITEPAGEPUBLISHING#0" : "STS#3";
        var body = JsonSerializer.Serialize(new
        {
            request = new Dictionary<string, object?>
            {
                ["Title"] = string.IsNullOrWhiteSpace(info.Title) ? targetUrl[(targetUrl.LastIndexOf('/') + 1)..] : info.Title,
                ["Url"] = targetUrl, ["Lcid"] = info.Language, ["ShareByEmailEnabled"] = false, ["Description"] = info.Description,
                ["WebTemplate"] = template, ["WebTemplateExtensionId"] = Guid.Empty.ToString(), ["SiteDesignId"] = Guid.Empty.ToString(), ["Owner"] = owner,
            }
        });
        var (status, text) = await PostAsync(rootUrl, "SPSiteManager/create", body, verbose: true, ct);
        if (status is < 200 or >= 300) return new Result(false, null, Loc.T("Prov_SiteFailed", status, Extract(text)));
        // SiteStatus: 1 provisioning, 2 ready, 3 error, 4 already exists
        for (var attempt = 0; attempt < 60; attempt++)
        {
            ct.ThrowIfCancellationRequested();
            var (ss, st) = await GetTextAsync(rootUrl, $"SPSiteManager/status?url='{Uri.EscapeDataString(targetUrl)}'", ct);
            if (ss is >= 200 and < 300)
            {
                var siteStatus = ExtractInt(st, "SiteStatus");
                if (siteStatus == 2) return new Result(true, targetUrl, null);
                if (siteStatus is 3 or 0 && attempt > 3) return new Result(false, null, Loc.T("Prov_SiteStatusError", siteStatus));
                if (siteStatus == 4) return new Result(true, targetUrl, null);
            }
            progress?.Report(Loc.T("Prov_Waiting", (attempt + 1) * 5));
            await Task.Delay(TimeSpan.FromSeconds(5), ct);
        }
        return new Result(false, null, Loc.T("Prov_TimedOut"));
    }

    // A group-connected Microsoft 365 site: the group is made first and SharePoint creates the site for it, with the address
    // /sites/<mail nickname>, which can differ from the address asked for when that name is taken.
    private async Task<Result> CreateGroupSiteAsync(SourceInfo info, string rootUrl, string nickname, string targetUrl, IProgress<string>? progress, CancellationToken ct)
    {
        progress?.Report(Loc.T("Prov_CreatingGroup", nickname));
        var group = await sp.GraphClient.Groups.PostAsync(new Group
        {
            DisplayName = string.IsNullOrWhiteSpace(info.Title) ? nickname : info.Title,
            Description = string.IsNullOrWhiteSpace(info.Description) ? null : info.Description,
            MailNickname = nickname, MailEnabled = true, SecurityEnabled = false, GroupTypes = ["Unified"],
            Visibility = string.Equals(info.Visibility, "Public", StringComparison.OrdinalIgnoreCase) ? "Public" : "Private",
        }, cancellationToken: ct) ?? throw new InvalidOperationException(Loc.T("Prov_GroupNotCreated"));
        // From here on the group exists, whatever happens to its site: every way out below that is not a success says so, or a second try
        // would make a second group.
        var groupName = $"{group.DisplayName ?? nickname} ({group.Id})";
        string? lastProblem = null;
        for (var attempt = 0; attempt < 60; attempt++)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                var site = await sp.GraphClient.Groups[group.Id].Sites["root"].GetAsync(cancellationToken: ct);
                if (!string.IsNullOrEmpty(site?.WebUrl)) return new Result(true, site.WebUrl, null);
            }
            catch (Microsoft.Graph.Models.ODataErrors.ODataError ex)
            {
                // Not found = not provisioned yet. "Access denied" is normal for a moment too, until the new membership is known everywhere;
                // when it stays, waiting longer does not help.
                lastProblem = ex.Error?.Message ?? ex.Message;
                if (ex.ResponseStatusCode is 401 or 403 && attempt >= 12) return new Result(false, null, Loc.T("Prov_GroupSiteDenied", groupName, lastProblem));
            }
            catch (Exception ex) when (!ct.IsCancellationRequested) { lastProblem = ex.Message; }   // a dropped or timed-out request: ask again
            progress?.Report(Loc.T("Prov_Waiting", (attempt + 1) * 5));
            await Task.Delay(TimeSpan.FromSeconds(5), ct);
        }
        return new Result(false, null, Loc.T("Prov_GroupSiteTimedOut", groupName, lastProblem ?? string.Empty).TrimEnd());
    }

    private async Task<string> CurrentLoginAsync(string siteUrl, CancellationToken ct)
    {
        var web = await GetJsonAsync(siteUrl, "web/currentuser?$select=LoginName,Email", ct, expectValue: false);
        if (web != null)
        {
            if (web.Value.TryGetProperty("Email", out var e) && e.GetString() is { Length: > 0 } email) return email;
            if (web.Value.TryGetProperty("LoginName", out var l)) return l.GetString() ?? string.Empty;
        }
        return string.Empty;
    }

    private static string Extract(string text)
    {
        try
        {
            using var doc = JsonDocument.Parse(text);
            if (doc.RootElement.TryGetProperty("odata.error", out var e) && e.TryGetProperty("message", out var m) && m.TryGetProperty("value", out var v)) return v.GetString() ?? text;
            if (doc.RootElement.TryGetProperty("error", out var e2) && e2.TryGetProperty("message", out var m2)) return m2.ToString();
        }
        catch (JsonException) { }
        return text.Length > 200 ? text[..200] + "..." : text;
    }

    private static int ExtractInt(string text, string name)
    {
        try
        {
            using var doc = JsonDocument.Parse(text);
            return Find(doc.RootElement, name);
        }
        catch (JsonException) { return -1; }
        static int Find(JsonElement el, string n)
        {
            if (el.ValueKind == JsonValueKind.Object)
                foreach (var p in el.EnumerateObject())
                {
                    if (p.Name == n && p.Value.ValueKind == JsonValueKind.Number) return p.Value.GetInt32();
                    var found = Find(p.Value, n);
                    if (found >= 0) return found;
                }
            return -1;
        }
    }

    private async Task<JsonElement?> GetJsonAsync(string siteUrl, string path, CancellationToken ct, bool expectValue = false)
    {
        var (status, text) = await GetTextAsync(siteUrl, path, ct);
        if (status is < 200 or >= 300) return null;
        try { using var doc = JsonDocument.Parse(text); return doc.RootElement.Clone(); }
        catch (JsonException) { return null; }
    }

    private async Task<(int Status, string Text)> GetTextAsync(string siteUrl, string path, CancellationToken ct) => await SendAsync(siteUrl, HttpMethod.Get, path, null, false, ct);
    private async Task<(int Status, string Text)> PostAsync(string siteUrl, string path, string body, bool verbose, CancellationToken ct) => await SendAsync(siteUrl, HttpMethod.Post, path, body, verbose, ct);

    private async Task<(int Status, string Text)> SendAsync(string siteUrl, HttpMethod method, string path, string? body, bool verbose, CancellationToken ct)
    {
        try
        {
            using var resp = await sp.SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(method, $"{siteUrl.TrimEnd('/')}/_api/{path}");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd(verbose ? "application/json;odata=verbose" : "application/json;odata=nometadata");
                if (body != null)
                {
                    r.Content = new StringContent(body, Encoding.UTF8);
                    r.Content.Headers.ContentType = MediaTypeHeaderValue.Parse(verbose ? "application/json;odata=verbose" : "application/json");
                }
                return r;
            }, siteUrl, cancellationToken: ct);
            return ((int)resp.StatusCode, await resp.Content.ReadAsStringAsync(ct));
        }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException) { return (0, ex.Message); }
    }
}
