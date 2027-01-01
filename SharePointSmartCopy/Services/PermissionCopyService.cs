using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

public class PermissionCopyService(SharePointService spService)
{
    // name→ID cache pre-loaded from the target site once per copy session
    private Dictionary<string, int> _targetRoleDefs = [];
    // RoleTypeKind -> ID of the target's built-in roles (Reader, Contributor, ...), the fallback when a role's NAME is not found
    // (a target site in another language calls "Full Control" something else).
    private Dictionary<int, int> _targetRoleKinds = [];

    // principal resolution caches for the duration of the copy session.
    // Concurrent — CopyObjectPermissionsAsync is called from parallel file-copy tasks.
    private readonly ResolutionCache _userCache  = new();
    private readonly ResolutionCache _groupCache = new();

    // Successful resolutions are kept for the whole session. A null (unresolved) result is kept only
    // briefly: EnsureUserAsync / GetSiteGroupIdAsync return null both for a principal that genuinely
    // isn't on the target AND for any transient failure (throttle, network). A permanent negative entry
    // turned one hiccup into a dropped grant — and a broken-inheritance item — for every later item.
    // The short TTL still spares repeat lookups for a genuinely missing principal.
    private sealed class ResolutionCache
    {
        private static readonly TimeSpan NegativeTtl = TimeSpan.FromSeconds(90);
        private readonly System.Collections.Concurrent.ConcurrentDictionary<string, (int? Id, DateTimeOffset Expires)> _map
            = new(StringComparer.OrdinalIgnoreCase);

        public bool TryGet(string key, out int? id)
        {
            if (_map.TryGetValue(key, out var e) && (e.Id != null || e.Expires > DateTimeOffset.UtcNow))
            {
                id = e.Id;
                return true;
            }
            id = null;
            return false;
        }

        public void Set(string key, int? id)
            => _map[key] = (id, id != null ? DateTimeOffset.MaxValue : DateTimeOffset.UtcNow + NegativeTtl);

        public void Clear() => _map.Clear();
    }

    // Call once before copy loops start. Pre-loads target role definitions in one request.
    public async Task InitializeAsync(string targetSiteUrl, CancellationToken ct = default)
    {
        (_targetRoleDefs, _targetRoleKinds) = await spService.GetAllRoleDefinitionsAsync(targetSiteUrl, ct);
        _userCache.Clear();
        _groupCache.Clear();
        _associated.Clear();
    }

    // Copies role assignments from sourceApiPath to targetApiPath.
    // hasUniquePermissions should come from the already-fetched item metadata — zero extra calls.
    // sourceApiPath / targetApiPath: e.g. "web/lists('guid')/items(3)"
    public async Task<PermissionCopyResult> CopyObjectPermissionsAsync(
        string sourceSiteUrl,
        string targetSiteUrl,
        string sourceApiPath,
        string targetApiPath,
        bool? hasUniquePermissions,
        string itemDisplayName,
        CancellationToken ct = default,
        string? targetAliasQuery = null)
    {
        // null = the source could not be asked (see TryGetHasUniqueRoleAssignmentsAsync): say so instead of
        // silently leaving the item with inherited permissions.
        if (hasUniquePermissions is null)
            return new PermissionCopyResult(itemDisplayName, 0, [], Loc.T("Svc_Perm_UniqueUnknown"));
        bool isRootWeb = string.Equals(targetApiPath, "web", StringComparison.OrdinalIgnoreCase);
        bool match     = MatchSource && !isRootWeb;
        if (hasUniquePermissions == false)
            return match
                ? await InheritAgainAsync(targetSiteUrl, targetApiPath, itemDisplayName, targetAliasQuery, ct)
                : new PermissionCopyResult(itemDisplayName, 0, []);

        // Guard BEFORE breaking inheritance: with an empty role-definition cache (failed/skipped
        // InitializeAsync) every role would fail "no such role on target" AFTER inheritance was
        // already broken — stripping the item's permissions down to the migrating account. Not
        // copying is recoverable; breaking without applying is destructive.
        if (_targetRoleDefs.Count == 0)
            return new PermissionCopyResult(itemDisplayName, 0, [],
                Loc.T("Svc_Perm_NoRoleDefs"));

        var assignments = await spService.GetRoleAssignmentsAsync(sourceSiteUrl, sourceApiPath, ct);
        if (assignments == null)
            return new PermissionCopyResult(itemDisplayName, 0, [],
                Loc.T("Svc_Perm_NoSource"));

        // "Limited Access" bindings are hierarchy plumbing SharePoint maintains itself and rejects
        // when granted directly — copying them only produced failed-role noise, and an object whose
        // unique assignments were ONLY Limited Access broke inheritance and applied nothing.
        static bool IsLimitedAccess(string roleName) =>
            roleName.Equals("Limited Access", StringComparison.OrdinalIgnoreCase) ||
            roleName.Equals("Web-Only Limited Access", StringComparison.OrdinalIgnoreCase);
        assignments = assignments
            .Select(a => a with { RoleNames = a.RoleNames.Where(r => !IsLimitedAccess(r)).ToList() })
            .Where(a => a.RoleNames.Count > 0)
            .ToList();

        // Sharing links are left out and counted: granting their hidden group would create an empty, useless group per shared file.
        var sharingLinks = assignments.RemoveAll(a => a.PrincipalType == 8 && SitePermissionSetupService.IsSharingLinkGroup(a.Title));

        if (assignments.Count == 0)
            return new PermissionCopyResult(itemDisplayName, 0, [], SharingLinksLeft: sharingLinks);

        // Work out everything that can be granted BEFORE touching the target: breaking inheritance first and then finding that no
        // principal or role can be resolved (cross-tenant users without a mapping, a role that is named differently on the target)
        // left the object reachable only by the migrating account.
        var skipped = new List<string>();
        var failed  = new List<string>();
        var plan    = new List<(string Title, string RoleName, int PrincipalId, int RoleDefId)>();
        foreach (var assignment in assignments)
        {
            int? principalId = await ResolvePrincipalAsync(sourceSiteUrl, targetSiteUrl, assignment, ct);
            if (principalId == null)
            {
                skipped.Add(string.IsNullOrEmpty(assignment.LoginName) ? assignment.Title : assignment.LoginName);
                // Cross-tenant: remember WHO could not be found so the report can offer to map them.
                if (spService.IsCrossTenant)
                    spService.Unresolved.Record(
                        IdentityMapper.DisplayIdentity(assignment.LoginName, assignment.Title),
                        IdentityMapper.DisplayIdentity(spService.Identity.MapPrincipal(assignment.LoginName, assignment.Title), assignment.Title),
                        "permission");
                continue;
            }

            foreach (var roleName in assignment.RoleNames)
            {
                if (TryResolveRoleDefinition(assignment, roleName, out var roleDefId))
                    plan.Add((assignment.Title, roleName, principalId.Value, roleDefId));
                else
                    // Role definition doesn't exist on target — record so the user sees it.
                    failed.Add(Loc.T("Svc_Perm_NoRoleSuffix", assignment.Title, roleName));
            }
        }

        if (plan.Count == 0)
        {
            // Nothing can be applied: leave the target as it is (still inheriting) and say why.
            var why = failed.Count > 0 ? string.Join("; ", failed.Take(3)) : string.Join("; ", skipped.Take(3));
            return new PermissionCopyResult(itemDisplayName, 0, skipped,
                isRootWeb ? null : Loc.T("Svc_Perm_NothingApplicableKept", why), failed, sharingLinks);
        }

        // The root web is already the top of the permission hierarchy — BreakRoleInheritance is
        // not valid on it and SharePoint returns 500 "Cannot change permissions of root web".
        if (!isRootWeb)
        {
            try
            {
                await spService.BreakPermissionInheritanceAsync(targetSiteUrl, targetApiPath, ct, targetAliasQuery);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                return new PermissionCopyResult(itemDisplayName, 0, [], Loc.T("Svc_Perm_BreakFailed", ex.Message), SharingLinksLeft: sharingLinks);
            }
        }

        int applied = 0;
        foreach (var (title, roleName, principalId, roleDefId) in plan)
        {
            try
            {
                await spService.AddRoleAssignmentAsync(targetSiteUrl, targetApiPath, principalId, roleDefId, ct, targetAliasQuery);
                applied++;
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                failed.Add(Loc.T("Svc_Perm_RoleError", title, roleName, ex.Message));
            }
        }

        // Inheritance was broken and every grant then failed — the target object is now accessible only to the migrating account.
        string? error = null;
        if (!isRootWeb && applied == 0 && failed.Count > 0)
            error = Loc.T("Svc_Perm_NoneApplied", string.Join("; ", failed.Take(3)));

        var removed = 0;
        var keptAccess = false;
        if (match)
        {
            // Access is only taken away when everything the source gives is in place: with someone or some role left out, what looks like
            // extra access could be the only access that person has.
            if (skipped.Count > 0 || failed.Count > 0) keptAccess = true;
            else (removed, keptAccess) = await RemoveExtraAccessAsync(targetSiteUrl, targetApiPath, targetAliasQuery,
                     plan.Select(p => (p.PrincipalId, p.RoleDefId)).ToHashSet(), failed, ct);
        }
        return new PermissionCopyResult(itemDisplayName, applied, skipped, error, failed, sharingLinks) { Removed = removed, KeptAccess = keptAccess };
    }

    // "Make permissions match the source" (off by default). Off, the copy only adds access. On, access the source does not give is also taken
    // away from the libraries, lists, folders, files and items it copies, and one that inherits on the source inherits again. Never the site itself.
    public bool MatchSource { get; set; }

    private async Task<PermissionCopyResult> InheritAgainAsync(string siteUrl, string apiPath, string name, string? aliasQuery, CancellationToken ct)
    {
        var own = await spService.TryGetHasUniqueRoleAssignmentsAsync(siteUrl, apiPath, ct, aliasQuery);
        if (own == false) return new PermissionCopyResult(name, 0, []);
        if (own == null) return new PermissionCopyResult(name, 0, [], Loc.T("Svc_Perm_TargetUnknown"));
        try { await spService.ResetPermissionInheritanceAsync(siteUrl, apiPath, ct, aliasQuery); }
        catch (Exception ex) when (!ct.IsCancellationRequested) { return new PermissionCopyResult(name, 0, [], ex.Message); }
        return new PermissionCopyResult(name, 0, []) { InheritsAgain = true };
    }

    private async Task<(int Removed, bool Kept)> RemoveExtraAccessAsync(string siteUrl, string apiPath, string? aliasQuery,
        HashSet<(int Principal, int Role)> wanted, List<string> failed, CancellationToken ct)
    {
        var present = await spService.GetRoleAssignmentsAsync(siteUrl, apiPath, ct, aliasQuery);
        var self    = await spService.GetOwnUserIdAsync(siteUrl, ct);
        if (present == null || self == null) return (0, true);
        var removed = 0;
        foreach (var holder in present)
        {
            // The copying account keeps its access (the run would stop without it), and sharing links are not part of the copy either way.
            if (holder.PrincipalId == self || (holder.PrincipalType == 8 && SitePermissionSetupService.IsSharingLinkGroup(holder.Title))) continue;
            foreach (var (role, kind) in holder.Roles ?? [])
            {
                if (kind == 1 || wanted.Contains((holder.PrincipalId, role))) continue;   // 1 = Limited Access, which SharePoint manages itself
                try { await spService.RemoveRoleAssignmentAsync(siteUrl, apiPath, holder.PrincipalId, role, ct, aliasQuery); removed++; }
                catch (Exception ex) when (!ct.IsCancellationRequested) { failed.Add($"{holder.Title}: {ex.Message}"); }
            }
        }
        return (removed, false);
    }

    // The target role for one of the source's roles: by name first (also right for custom roles), then, for a built-in role, by its
    // RoleTypeKind so a target site in another language still gets Reader / Contributor / Full Control / Edit.
    private bool TryResolveRoleDefinition(RoleAssignmentInfo assignment, string roleName, out int roleDefId)
    {
        if (_targetRoleDefs.TryGetValue(roleName, out roleDefId)) return true;
        if (assignment.RoleKinds != null && assignment.RoleKinds.TryGetValue(roleName, out var kind) &&
            kind > 0 && _targetRoleKinds.TryGetValue(kind, out roleDefId))
            return true;
        roleDefId = 0;
        return false;
    }

    // Set by the caller (the view model) so the groups made on the target can be told to the user.
    public event Action<string>? GroupCreated;
    // A group the target lacks is created (empty) so its grants are not lost; off, such a grant is skipped and reported as before.
    public bool CreateMissingGroups { get; set; } = true;

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, Task<SharePointService.AssociatedGroups>> _associated = new(StringComparer.OrdinalIgnoreCase);
    private async Task<SharePointService.AssociatedGroups> AssociatedAsync(string siteUrl, CancellationToken ct)
    {
        var key  = siteUrl.TrimEnd('/');
        var task = _associated.GetOrAdd(key, u => spService.GetAssociatedGroupsAsync(u, ct));
        var known = false;
        try
        {
            var groups = await task;
            known = groups.Known;
            return groups;
        }
        // A failed or canceled read is asked again next time instead of being remembered for the whole session.
        finally { if (!known) _associated.TryRemove(new KeyValuePair<string, Task<SharePointService.AssociatedGroups>>(key, task)); }
    }

    // A group the target does not have under that name. The source's Owners / Members / Visitors groups ("Team Site Owners") are named after the
    // site, so they never match by title: they are mapped to the target's own Owners / Members / Visitors. Any other group is created.
    private async Task<int?> ResolveMissingGroupAsync(string sourceSiteUrl, string targetSiteUrl, string groupTitle, CancellationToken ct)
    {
        var source = await AssociatedAsync(sourceSiteUrl, ct);
        var target = await AssociatedAsync(targetSiteUrl, ct);
        // Without both answers this could be the source's own Owners / Members / Visitors group: leave the grant out (and say so) rather than
        // create an empty group in its place.
        if (!source.Known || !target.Known) return null;
        static bool Is((int Id, string Title)? g, string title) => g is { } v && string.Equals(v.Title, title, StringComparison.OrdinalIgnoreCase);
        if (Is(source.Owners, groupTitle) && target.Owners is { } o) return o.Id;
        if (Is(source.Members, groupTitle) && target.Members is { } m) return m.Id;
        if (Is(source.Visitors, groupTitle) && target.Visitors is { } v) return v.Id;
        if (!CreateMissingGroups) return null;
        var created = await spService.CreateSiteGroupAsync(targetSiteUrl, groupTitle, ct);
        if (created != null) GroupCreated?.Invoke(Loc.T("Svc_Perm_GroupCreated", groupTitle));
        // The create is refused when the group is there after all (the first lookup failed, or someone else just made it).
        return created ?? await spService.GetSiteGroupIdAsync(targetSiteUrl, groupTitle, ct);
    }

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, Lazy<Task<int?>>> _groupsInFlight = new(StringComparer.OrdinalIgnoreCase);

    private async Task<int?> ResolveGroupAsync(string sourceSiteUrl, string targetSiteUrl, string groupTitle, CancellationToken ct)
    {
        // answered between the caller's cache check and this lookup starting
        if (_groupCache.TryGet(groupTitle, out var cached)) return cached;
        var id = await spService.GetSiteGroupIdAsync(targetSiteUrl, groupTitle, ct);
        // Not there under that name: the source's standard groups map to the target's, anything else is created.
        id ??= await ResolveMissingGroupAsync(sourceSiteUrl, targetSiteUrl, groupTitle, ct);
        _groupCache.Set(groupTitle, id);   // before the in-flight entry is dropped, so nobody can start a second lookup in between
        return id;
    }

    private async Task<int?> ResolvePrincipalAsync(
        string sourceSiteUrl, string targetSiteUrl, RoleAssignmentInfo assignment, CancellationToken ct)
    {
        // PrincipalType 8 = SharePoint group → resolve by title
        if (assignment.PrincipalType == 8)
        {
            // Cross-tenant: a group's target name can differ — an override keyed by its title remaps it.
            var groupTitle = spService.Identity.MapPrincipal(string.Empty, assignment.Title);
            if (_groupCache.TryGet(groupTitle, out var cached))
                return cached;
            // Many files copied at once can name the same missing group. One of them resolves (and creates) it and the others wait for that
            // answer: separate attempts made the second create fail, and its "not found" then replaced the good id for everyone.
            var lookup = _groupsInFlight.GetOrAdd(groupTitle,
                t => new Lazy<Task<int?>>(() => ResolveGroupAsync(sourceSiteUrl, targetSiteUrl, t, ct)));
            try { return await lookup.Value; }
            finally { _groupsInFlight.TryRemove(new KeyValuePair<string, Lazy<Task<int?>>>(groupTitle, lookup)); }
        }

        // PrincipalType 1 (user) or 4 (AAD security group) → resolve via ensureuser.
        // Cross-tenant: map the source login (domain swap / explicit override) to its target identity first.
        var loginKey = spService.Identity.MapPrincipal(assignment.LoginName, assignment.Title);
        if (_userCache.TryGet(loginKey, out var cachedUser))
            return cachedUser;
        var userId = await spService.EnsureUserAsync(targetSiteUrl, loginKey, ct);
        _userCache.Set(loginKey, userId);
        return userId;
    }
}

public record PermissionCopyResult(
    string ItemName,
    int Applied,
    List<string> SkippedPrincipals,
    string? Error = null,
    List<string>? FailedRoles = null,
    int SharingLinksLeft = 0)
{
    // Set only with "Make permissions match the source".
    public int Removed { get; init; }
    public bool KeptAccess { get; init; }      // extra access may be left, because not everything could be matched
    public bool InheritsAgain { get; init; }

    // True when there is anything worth showing in the copy log.
    public bool HasActivity => Applied > 0 || Removed > 0 || InheritsAgain || SkippedPrincipals.Count > 0
                            || Error != null || (FailedRoles?.Count ?? 0) > 0 || SharingLinksLeft > 0;

    // Everything that was left out, as the tail of a result line ("; skipped 2 unresolvable: ...; 1 failed: ...").
    public string LeftOutText()
    {
        var text = string.Empty;
        if (InheritsAgain) text += Loc.T("Svc_PermInheritsAgain");
        if (Removed > 0) text += Loc.T("Svc_PermRemoved", Removed);
        if (KeptAccess) text += Loc.T("Svc_PermKeptAccess");
        if (SkippedPrincipals.Count > 0) text += Loc.T("Svc_PermSkipped", SkippedPrincipals.Count, string.Join(", ", SkippedPrincipals));
        if (FailedRoles is { Count: > 0 }) text += Loc.T("Svc_PermFailed", FailedRoles.Count, string.Join(", ", FailedRoles.Take(3)));
        if (SharingLinksLeft > 0) text += Loc.T("Svc_PermSharingLinks", SharingLinksLeft);
        return text;
    }
}
