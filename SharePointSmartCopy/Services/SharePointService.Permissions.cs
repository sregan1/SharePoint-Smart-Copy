using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Kiota.Abstractions;
using Microsoft.Kiota.Abstractions.Authentication;
using Microsoft.Kiota.Http.HttpClientLibrary;
using SharePointSmartCopy.Models;
using SpColumnDef  = SharePointSmartCopy.Models.ColumnDefinition;
using SpColumnMap  = SharePointSmartCopy.Models.ColumnMapping;

namespace SharePointSmartCopy.Services;

// Partial class SharePointService: Permissions. The shared fields, constructor and core setup live in SharePointService.cs.
public partial class SharePointService
{
    // ── Permissions ───────────────────────────────────────────────────────────

    // Checks whether a single SP object has unique (broken) permissions.
    // apiPath examples: "web/lists('{guid}')", "web"
    // Returns null when the answer could not be read (throttling that outlasted the retries, a 401/403, a network
    // error) so the caller can tell "inherits" from "we could not find out". Reporting false there silently skipped
    // the permission copy under load. Cancellation is never swallowed.
    public async Task<bool?> TryGetHasUniqueRoleAssignmentsAsync(
        string siteUrl, string apiPath, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/{apiPath}?$select=HasUniqueRoleAssignments";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);
            return doc.RootElement.TryGetProperty("HasUniqueRoleAssignments", out var v) ? v.GetBoolean() : null;
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { return null; }
    }

    // Kept for callers that only need a yes/no and treat "unknown" as "no".
    public async Task<bool> GetHasUniqueRoleAssignmentsAsync(
        string siteUrl, string apiPath, CancellationToken ct = default)
        => await TryGetHasUniqueRoleAssignmentsAsync(siteUrl, apiPath, ct) == true;

    // Returns null on a genuine READ failure (distinct from a real empty list) so the caller can
    // tell "this item truly has no unique role assignments" from "we couldn't find out" — the two
    // used to look identical (both `[]`), so a transient failure reading the SOURCE permissions
    // silently reported "0 applied, no error" instead of skipping the item to retry later, and the
    // target was left with only inherited permissions with nothing in the log to explain why.
    public async Task<List<RoleAssignmentInfo>?> GetRoleAssignmentsAsync(
        string siteUrl, string apiPath, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/{apiPath}/roleassignments" +
                  "?$expand=Member,RoleDefinitionBindings&$select=Member/Id,Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);
            if (!doc.RootElement.TryGetProperty("value", out var vals)) return [];

            var result = new List<RoleAssignmentInfo>();
            foreach (var el in vals.EnumerateArray())
            {
                if (!el.TryGetProperty("Member", out var member)) continue;
                var pid        = member.TryGetProperty("Id",            out var idEl)   ? idEl.GetInt32()          : 0;
                var loginName  = member.TryGetProperty("LoginName",     out var lnEl)   ? lnEl.GetString() ?? ""   : "";
                var title      = member.TryGetProperty("Title",         out var tEl)    ? tEl.GetString()  ?? ""   : "";
                var ptype      = member.TryGetProperty("PrincipalType", out var ptEl)   ? ptEl.GetInt32()          : 0;
                var roleNames  = new List<string>();
                var roleKinds  = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                if (el.TryGetProperty("RoleDefinitionBindings", out var rdbs))
                    foreach (var rdb in rdbs.EnumerateArray())
                        if (rdb.TryGetProperty("Name", out var nm))
                        {
                            var roleName = nm.GetString() ?? "";
                            roleNames.Add(roleName);
                            if (rdb.TryGetProperty("RoleTypeKind", out var rk) && rk.ValueKind == JsonValueKind.Number)
                                roleKinds[roleName] = rk.GetInt32();
                        }
                result.Add(new RoleAssignmentInfo(pid, ptype, loginName, title, roleNames, roleKinds));
            }
            return result;
        }
        catch { return null; }
    }

    // aliasQuery: the value of an OData parameter alias used in apiPath (e.g. "@p='<path>'" for "GetFileByServerRelativePath(decodedurl=@p)"),
    // appended to the query string. A deep file path inside the URL PATH is refused by SharePoint (maxUrlLength); in the query string it is not.
    public async Task BreakPermissionInheritanceAsync(
        string siteUrl, string apiPath, CancellationToken ct = default, string? aliasQuery = null)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/{apiPath}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)" +
                  (aliasQuery == null ? "" : "?" + aliasQuery);
        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Content = new StringContent(string.Empty, System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct);
        if (!resp.IsSuccessStatusCode)
        {
            var body = await resp.Content.ReadAsStringAsync(ct);
            throw new HttpRequestException(Loc.T("Svc_Sp_BreakPermissionInheritanceFailed", (int)resp.StatusCode, body));
        }
    }

    public async Task AddRoleAssignmentAsync(
        string siteUrl, string apiPath, int principalId, int roleDefId, CancellationToken ct = default, string? aliasQuery = null)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/{apiPath}/roleassignments/addroleassignment(principalid={principalId},roleDefId={roleDefId})" +
                  (aliasQuery == null ? "" : "?" + aliasQuery);
        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Content = new StringContent(string.Empty, System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct);
        if (!resp.IsSuccessStatusCode)
        {
            var errBody = await resp.Content.ReadAsStringAsync(ct);
            throw new HttpRequestException(Loc.T("Svc_Sp_AddRoleAssignmentFailed", (int)resp.StatusCode, errBody));
        }
    }

    public async Task<int?> EnsureUserAsync(
        string siteUrl, string loginName, CancellationToken ct = default)
    {
        // Cache successes only — the set of distinct emails needing resolution across a library is
        // typically tens, so this collapses thousands of redundant POSTs to one per account. A
        // failure is NOT cached: it could be a transient throttle/error rather than "this account
        // doesn't exist on this site", and caching it would permanently misreport every later folder
        // sharing that author/editor as unresolvable (the same failure class as the lookup-value
        // cache poisoning bug this app has hit before).
        var cacheKey = $"{siteUrl}|{loginName}";
        if (_ensureUserCache.TryGetValue(cacheKey, out var cachedId)) return cachedId;

        var url  = $"{siteUrl.TrimEnd('/')}/_api/web/ensureuser";
        var body = JsonSerializer.Serialize(new { logonName = loginName });
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Post, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                r.Content = new StringContent(body, System.Text.Encoding.UTF8, "application/json");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var respBody = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(respBody);
            int? id = doc.RootElement.TryGetProperty("Id", out var ip) ? ip.GetInt32() : null;
            if (id != null) _ensureUserCache[cacheKey] = id;
            if (id != null && doc.RootElement.TryGetProperty("LoginName", out var lp) && lp.ValueKind == JsonValueKind.String)
                _ensuredLoginCache[cacheKey] = lp.GetString()!;
            return id;
        }
        catch { return null; }
    }

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> _ensuredLoginCache = new();

    // The login the TARGET site itself uses for a person, for stamping Author/Editor. A guest's login is the
    // "user_ext.com#EXT#@tenant" form, so "i:0#.f|membership|<real email>" does not match them and SharePoint silently
    // stamps the calling account instead. Ask the site: ensureuser first (it returns the true LoginName), then the site's
    // user list by email. Null when the person cannot be found.
    internal async Task<string?> ResolveTargetLoginAsync(string siteUrl, string email, CancellationToken ct = default)
    {
        // Already a claims login: still register it on the target site first (a person who never visited it is not in its user
        // list, and naming one makes the whole write fail), and use the login the site itself reports.
        if (email.Contains('|'))
        {
            if (await EnsureUserAsync(siteUrl, email, ct) == null) return null;
            return _ensuredLoginCache.TryGetValue($"{siteUrl}|{email}", out var knownLogin) ? knownLogin : email;
        }
        // The bare address first: SharePoint then looks the person up in the directory. The claims form below is only a guess (the sign-in
        // name of a guest, or of anyone whose mail differs from it, is another one), and when a site already holds an entry under that guess
        // it is taken for real. Only a person counts: an address can also belong to a group.
        if (email.Contains('@') && await EnsureUserAsync(siteUrl, email, ct) != null
            && _ensuredLoginCache.TryGetValue($"{siteUrl}|{email}", out var direct)
            && direct.StartsWith("i:0#.f|membership|", StringComparison.OrdinalIgnoreCase))
            return direct;

        var claims = $"i:0#.f|membership|{email}";
        var key    = $"{siteUrl}|{claims}";
        if (await EnsureUserAsync(siteUrl, claims, ct) != null)
            return _ensuredLoginCache.TryGetValue(key, out var login) ? login : claims;

        // ensureuser can fail for a guest addressed by their real email: look for them in the site's user list.
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/siteusers?$select=LoginName&$filter=Email eq '{Uri.EscapeDataString(email.Replace("'", "''"))}'";
        try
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
            if (doc.RootElement.TryGetProperty("value", out var users))
                foreach (var u in users.EnumerateArray())
                    if (u.TryGetProperty("LoginName", out var ln) && ln.GetString() is { Length: > 0 } name &&
                        name.StartsWith("i:0#.f|membership|", StringComparison.OrdinalIgnoreCase))
                        return name;
        }
        catch { }
        return null;
    }

    // "Not found" results, remembered briefly. EnsureUserAsync deliberately never caches a failure (it could
    // be a throttle), but across thousands of files the same unmapped author would cost one failing round
    // trip per file. A short memory collapses that; it is short so a transient failure heals quickly.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, DateTimeOffset> _missingUsersUntil
        = new(StringComparer.OrdinalIgnoreCase);
    private static readonly TimeSpan MissingUserMemory = TimeSpan.FromSeconds(30);

    // Does this account (email or claims login) exist in the TARGET tenant? Resolving it also registers it
    // on the target site's user list, which the copy needs anyway before it can stamp or grant it.
    internal async Task<bool> TargetUserExistsAsync(string siteUrl, string login, CancellationToken ct = default)
    {
        var key = $"{siteUrl}|{login}";
        if (_missingUsersUntil.TryGetValue(key, out var until) && until > DateTimeOffset.UtcNow) return false;
        if (await EnsureUserAsync(siteUrl, login, ct) != null)
        {
            _missingUsersUntil.TryRemove(key, out _);
            return true;
        }
        _missingUsersUntil[key] = DateTimeOffset.UtcNow + MissingUserMemory;
        return false;
    }

    // Cross-tenant: a person column naming someone who does not exist in the target makes the whole
    // ValidateUpdateListItem call fail (the commit is all-or-nothing), taking every other field and the dates
    // down with it. Check each person first: the missing ones are recorded for the report and left out, and
    // everything else still lands. Returns null when nobody is left. Same-tenant: returns the value untouched.
    private async Task<object?> DropUnresolvedPeopleAsync(string siteUrl, object value, CancellationToken ct)
    {
        if (!IsCrossTenant || value is not PersonFieldValue person) return value;
        var keep = new List<string>();
        foreach (var login in person.Logins)
        {
            var mapped = Identity.MapLogin(login);
            if (await TargetUserExistsAsync(siteUrl, mapped, ct)) keep.Add(login);
            else Unresolved.Record(IdentityMapper.DisplayIdentity(login, null), IdentityMapper.DisplayIdentity(mapped, null), "person column");
        }
        return keep.Count == 0 ? null : new PersonFieldValue([.. keep]);
    }

    public async Task<int?> GetSiteGroupIdAsync(
        string siteUrl, string groupTitle, CancellationToken ct = default)
    {
        var encoded = Uri.EscapeDataString(groupTitle.Replace("'", "''"));
        var url     = $"{siteUrl.TrimEnd('/')}/_api/web/sitegroups/getbyname('{encoded}')?$select=Id";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var respBody = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(respBody);
            return doc.RootElement.TryGetProperty("Id", out var ip) ? ip.GetInt32() : null;
        }
        catch { return null; }
    }

    // The site's three standard groups (Owners, Members, Visitors) with their ids and titles; a part is null when the site has no such group.
    public sealed record AssociatedGroups((int Id, string Title)? Owners, (int Id, string Title)? Members, (int Id, string Title)? Visitors)
    {
        // False when the site could not be asked: "no such group" and "do not know" must not be confused, or the source's Owners group would be
        // created on the target as a new, empty group.
        public bool Known { get; init; } = true;
    }

    public async Task<AssociatedGroups> GetAssociatedGroupsAsync(string siteUrl, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web?$select=AssociatedOwnerGroup/Id,AssociatedOwnerGroup/Title,AssociatedMemberGroup/Id,AssociatedMemberGroup/Title," +
                  "AssociatedVisitorGroup/Id,AssociatedVisitorGroup/Title&$expand=AssociatedOwnerGroup,AssociatedMemberGroup,AssociatedVisitorGroup";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return new AssociatedGroups(null, null, null) { Known = false };
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            (int, string)? Read(string name) =>
                doc.RootElement.TryGetProperty(name, out var g) && g.ValueKind == JsonValueKind.Object && g.TryGetProperty("Id", out var id)
                    ? (id.GetInt32(), g.TryGetProperty("Title", out var t) ? t.GetString() ?? "" : "")
                    : null;
            return new AssociatedGroups(Read("AssociatedOwnerGroup"), Read("AssociatedMemberGroup"), Read("AssociatedVisitorGroup"));
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { return new AssociatedGroups(null, null, null) { Known = false }; }
    }

    // Creates an (empty) SharePoint group on the site and returns its id, or null when it could not be created. Members are not copied:
    // who belongs to a group is for the target's owners to decide (and a member list may not map across tenants anyway).
    public async Task<int?> CreateSiteGroupAsync(string siteUrl, string title, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/sitegroups";
        var payload = JsonSerializer.Serialize(new { Title = title, Description = Loc.T("Svc_Perm_GroupDescription") });
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Post, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                r.Content = new StringContent(payload, System.Text.Encoding.UTF8, "application/json");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            return doc.RootElement.TryGetProperty("Id", out var id) ? id.GetInt32() : null;
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { return null; }
    }

    // Loads all role definitions for the site: name -> ID, and RoleTypeKind -> ID for the built-in roles (kind 0 is a custom role and
    // is not unique, so it is left out of the kind map).
    public async Task<(Dictionary<string, int> ByName, Dictionary<int, int> ByKind)> GetAllRoleDefinitionsAsync(
        string siteUrl, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/roledefinitions?$select=Id,Name,RoleTypeKind";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return ([], []);
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);
            if (!doc.RootElement.TryGetProperty("value", out var vals)) return ([], []);
            var byName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var byKind = new Dictionary<int, int>();
            foreach (var el in vals.EnumerateArray())
            {
                var id   = el.TryGetProperty("Id",   out var idEl)   ? idEl.GetInt32()        : 0;
                var name = el.TryGetProperty("Name", out var nameEl) ? nameEl.GetString() ?? "" : "";
                if (id > 0 && !string.IsNullOrEmpty(name))
                    byName[name] = id;
                if (id > 0 && el.TryGetProperty("RoleTypeKind", out var rk) && rk.ValueKind == JsonValueKind.Number && rk.GetInt32() is > 0 and var kind)
                    byKind.TryAdd(kind, id);
            }
            return (byName, byKind);
        }
        catch { return ([], []); }
    }

    private sealed class TokenProvider : IAccessTokenProvider
    {
        private readonly TenantRouter _router;
        public TokenProvider(TenantRouter router) => _router = router;

        public AllowedHostsValidator AllowedHostsValidator { get; } =
            new AllowedHostsValidator(["graph.microsoft.com"]);

        public async Task<string> GetAuthorizationTokenAsync(
            Uri uri,
            Dictionary<string, object>? additionalAuthenticationContext = null,
            CancellationToken cancellationToken = default)
            => await _router.ForGraphUri(uri).GetAccessTokenAsync(cancellationToken: cancellationToken);
    }
}
