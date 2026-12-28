using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// "Copy site groups, members and permission levels" (Site scope, with Copy permissions): what the site's access is built from, before the site's
// own role assignments are copied:
//   1. custom permission levels (role definitions) that the target does not have;
//   2. the members of every SharePoint group (Owners, Members, Visitors and the custom groups), added to the target's group of the same name;
//   3. the site collection administrators.
// People are mapped like everywhere else (IdentityMapper). It adds people to groups and makes people administrators, so it is opt-in. A person
// the target cannot resolve, a security group from another tenant, and "everyone" claims are skipped and listed.
public sealed class SitePermissionSetupService(SharePointService sp)
{
    public sealed record Outcome(int LevelsCreated, int MembersAdded, int AdminsAdded, List<string> Left, List<string> Failed)
    {
        public int Applied => LevelsCreated + MembersAdded + AdminsAdded;
    }

    // Logins that are not people to copy: the system account, the SharePoint app, and the "everyone" claims (their target equivalents differ).
    private static bool IsSystemLogin(string login) =>
        login.Contains("SHAREPOINT\\system", StringComparison.OrdinalIgnoreCase) || login.Contains("app@sharepoint", StringComparison.OrdinalIgnoreCase)
        || login.StartsWith("c:0(.s|true", StringComparison.OrdinalIgnoreCase) || login.Contains("spo-grid-all-users", StringComparison.OrdinalIgnoreCase)
        || login.Contains("SHAREPOINT\\", StringComparison.OrdinalIgnoreCase);

    // The hidden group SharePoint keeps behind each sharing link. It belongs to one link on one item, so it cannot be recreated on the target.
    internal static bool IsSharingLinkGroup(string title) => title.StartsWith("SharingLinks.", StringComparison.OrdinalIgnoreCase);

    private static bool IsSystemGroup(string title) =>
        IsSharingLinkGroup(title) || title.StartsWith("Limited Access", StringComparison.OrdinalIgnoreCase)
        || title is "Excel Services Viewers" or "Style Resource Readers" or "Translation Managers" or "Restricted Readers" or "Quick Deploy Users" or "Designers" or "Viewers";

    // 1. Custom permission levels. Run BEFORE the role definitions of the target are read for copying role assignments.
    public async Task<(int Created, List<string> Failed)> CopyPermissionLevelsAsync(string sourceUrl, string targetUrl, CancellationToken ct)
    {
        var failed = new List<string>();
        var source = await ReadAsync(sourceUrl, "web/roledefinitions?$select=Id,Name,Description,Order,RoleTypeKind,BasePermissions", ct);
        var targetNames = (await sp.GetAllRoleDefinitionsAsync(targetUrl, ct)).ByName;
        var created = 0;
        if (source == null) return (0, [Loc.T("Perm_LevelsNotRead")]);
        foreach (var rd in source.Value.EnumerateArray())
        {
            ct.ThrowIfCancellationRequested();
            var name = rd.TryGetProperty("Name", out var n) ? n.GetString() ?? "" : "";
            var kind = rd.TryGetProperty("RoleTypeKind", out var k) && k.ValueKind == JsonValueKind.Number ? k.GetInt32() : 0;
            if (kind != 0 || name.Length == 0 || targetNames.ContainsKey(name)) continue;   // only custom levels the target does not have
            var bp = rd.TryGetProperty("BasePermissions", out var b) ? b : default;
            var high = bp.ValueKind == JsonValueKind.Object && bp.TryGetProperty("High", out var h) ? h.ToString() : "0";
            var low  = bp.ValueKind == JsonValueKind.Object && bp.TryGetProperty("Low", out var l) ? l.ToString() : "0";
            var body = JsonSerializer.Serialize(new Dictionary<string, object?>
            {
                ["__metadata"] = new { type = "SP.RoleDefinition" },
                ["Name"] = name,
                ["Description"] = rd.TryGetProperty("Description", out var d) ? d.GetString() ?? string.Empty : string.Empty,
                ["Order"] = rd.TryGetProperty("Order", out var o) && o.ValueKind == JsonValueKind.Number ? o.GetInt32() : 100,
                ["BasePermissions"] = new Dictionary<string, object> { ["__metadata"] = new { type = "SP.BasePermissions" }, ["High"] = high, ["Low"] = low },
            });
            var (status, text) = await SendAsync(targetUrl, HttpMethod.Post, "web/roledefinitions", body, verbose: true, ct);
            if (status is >= 200 and < 300) created++;
            else failed.Add(Loc.T("Perm_LevelFailed", name, status, Short(text)));
        }
        return (created, failed);
    }

    // 2 and 3. Group members and site collection administrators. Run AFTER the target's groups exist (the role assignments step creates the
    // missing ones), so a custom group is found by title; a group still missing is created here (empty) and then filled.
    public async Task<Outcome> CopyGroupMembersAndAdminsAsync(string sourceUrl, string targetUrl, int levelsCreated, List<string> levelFailures, CancellationToken ct)
    {
        var left = new List<string>();
        var failed = new List<string>(levelFailures);
        int members = 0, admins = 0;

        var sourceAssoc = await sp.GetAssociatedGroupsAsync(sourceUrl, ct);
        var targetAssoc = await sp.GetAssociatedGroupsAsync(targetUrl, ct);
        var groups = await ReadAsync(sourceUrl, "web/sitegroups?$select=Id,Title,Description", ct);
        if (groups == null) failed.Add(Loc.T("Perm_GroupsNotRead"));
        else
        {
            foreach (var g in groups.Value.EnumerateArray())
            {
                ct.ThrowIfCancellationRequested();
                var gid = g.GetProperty("Id").GetInt32();
                var title = g.TryGetProperty("Title", out var t) ? t.GetString() ?? "" : "";
                if (title.Length == 0 || IsSystemGroup(title)) continue;

                // the target group: the standard three map to the target's own, a custom group is found by title or created empty
                int? targetGroup = sourceAssoc.Owners is { } so && so.Id == gid ? targetAssoc.Owners?.Id
                                 : sourceAssoc.Members is { } sm && sm.Id == gid ? targetAssoc.Members?.Id
                                 : sourceAssoc.Visitors is { } sv && sv.Id == gid ? targetAssoc.Visitors?.Id
                                 : null;
                var mappedTitle = sp.Identity.MapPrincipal(string.Empty, title);
                targetGroup ??= await sp.GetSiteGroupIdAsync(targetUrl, mappedTitle, ct) ?? await sp.CreateSiteGroupAsync(targetUrl, mappedTitle, ct);
                if (targetGroup == null) { failed.Add(Loc.T("Perm_GroupMissing", title)); continue; }

                var users = await ReadAsync(sourceUrl, $"web/sitegroups/getbyid({gid})/users?$select=Id,LoginName,Title,Email,PrincipalType", ct);
                if (users == null) { failed.Add(Loc.T("Perm_MembersNotRead", title)); continue; }
                foreach (var u in users.Value.EnumerateArray())
                {
                    var login = u.TryGetProperty("LoginName", out var ln) ? ln.GetString() ?? "" : "";
                    var display = u.TryGetProperty("Title", out var dn) ? dn.GetString() ?? login : login;
                    if (login.Length == 0 || IsSystemLogin(login)) continue;
                    var mapped = sp.Identity.MapPrincipal(login, display);
                    var outcome = await AddUserToGroupAsync(targetUrl, targetGroup.Value, mapped, ct);
                    if (outcome == null) members++;
                    else left.Add($"{title}: {display} ({outcome})");
                }
            }
        }

        // site collection administrators
        var adminList = await ReadAsync(sourceUrl, "web/siteusers?$filter=IsSiteAdmin eq true&$select=Id,LoginName,Title,Email,PrincipalType", ct);
        if (adminList != null)
        {
            foreach (var u in adminList.Value.EnumerateArray())
            {
                ct.ThrowIfCancellationRequested();
                var login = u.TryGetProperty("LoginName", out var ln) ? ln.GetString() ?? "" : "";
                var display = u.TryGetProperty("Title", out var dn) ? dn.GetString() ?? login : login;
                if (login.Length == 0 || IsSystemLogin(login)) continue;
                var mapped = sp.Identity.MapPrincipal(login, display);
                var id = await sp.EnsureUserAsync(targetUrl, mapped, ct);
                if (id == null) { left.Add($"{Loc.T("Perm_AdminLabel")}: {display} ({Loc.T("Perm_NotOnTarget")})"); continue; }
                var (status, text) = await SendAsync(targetUrl, HttpMethod.Post, $"web/siteusers/getbyid({id})", "{\"IsSiteAdmin\":true}", verbose: false, ct, merge: true);
                if (status is >= 200 and < 300) admins++;
                else failed.Add(Loc.T("Perm_AdminFailed", display, status, Short(text)));
            }
        }
        else failed.Add(Loc.T("Perm_AdminsNotRead"));
        return new Outcome(levelsCreated, members, admins, left, failed);
    }

    // null when the person is now in the group (or already was); else the short reason they were left out.
    private async Task<string?> AddUserToGroupAsync(string targetUrl, int groupId, string login, CancellationToken ct)
    {
        var id = await sp.EnsureUserAsync(targetUrl, login, ct);
        if (id == null) return Loc.T("Perm_NotOnTarget");
        var (status, text) = await SendAsync(targetUrl, HttpMethod.Post, $"web/sitegroups/getbyid({groupId})/users", JsonSerializer.Serialize(new { LoginName = login }), verbose: false, ct);
        return status is >= 200 and < 300 ? null : Loc.T("Perm_AddFailed", status);
    }

    private static string Short(string text) => text.Length <= 140 ? text : text[..140] + "...";

    private async Task<JsonElement?> ReadAsync(string siteUrl, string path, CancellationToken ct)
    {
        var (status, text) = await SendAsync(siteUrl, HttpMethod.Get, path, null, verbose: false, ct);
        if (status is < 200 or >= 300) return null;
        try
        {
            using var doc = JsonDocument.Parse(text);
            return doc.RootElement.TryGetProperty("value", out var v) ? v.Clone() : null;
        }
        catch (JsonException) { return null; }
    }

    private async Task<(int Status, string Text)> SendAsync(string siteUrl, HttpMethod method, string path, string? body, bool verbose, CancellationToken ct, bool merge = false)
    {
        try
        {
            using var resp = await sp.SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(method, $"{siteUrl.TrimEnd('/')}/_api/{path}");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd(verbose ? "application/json;odata=verbose" : "application/json;odata=nometadata");
                if (merge) { r.Headers.Add("X-HTTP-Method", "MERGE"); r.Headers.Add("IF-MATCH", "*"); }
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
