using Microsoft.Graph.Models;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// "Copy only what changed since the last run": Microsoft Graph change tracking (delta) on the source library. SharePoint supports delta only
// on the library ROOT, and its change list has ids and parents but no paths, so the caller keeps a small tree of what it has seen (DeltaState).
public partial class SharePointService
{
    private static readonly string[] DeltaSelect =
        ["id", "name", "file", "folder", "package", "size", "lastModifiedDateTime", "createdDateTime", "createdBy", "lastModifiedBy", "parentReference", "root", "deleted"];

    public async Task<string> GetDriveRootIdAsync(string driveId, CancellationToken ct = default)
    {
        var root = await Graph.Drives[driveId].Root.GetAsync(cfg => cfg.QueryParameters.Select = ["id"], ct);
        return root?.Id ?? throw new InvalidOperationException("The library root could not be read.");
    }

    // A bookmark for "from now on": Graph answers delta?token=latest with no items and the link to continue from. Taken BEFORE the full read of
    // a first run, so anything that changes while that read is under way is listed by the next run (listing it twice is harmless).
    public async Task<string?> GetLatestDeltaLinkAsync(string driveId, CancellationToken ct = default)
    {
        try
        {
            var builder = Graph.Drives[driveId].Items["root"].DeltaWithToken("latest");
            var page = await builder.GetAsDeltaWithTokenGetResponseAsync(cancellationToken: ct);
            while (page != null)
            {
                if (page.OdataDeltaLink != null) return page.OdataDeltaLink;
                if (page.OdataNextLink == null) return null;
                page = await builder.WithUrl(page.OdataNextLink).GetAsDeltaWithTokenGetResponseAsync(cancellationToken: ct);
            }
            return null;
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception) { return null; }
    }

    // The files changed since the saved bookmark, under the selected item (rootId), with their paths relative to it. Pages through the whole
    // change list first (so a failure cannot leave half of it consumed), then updates the saved tree and returns the new state in result.
    public async Task<List<SourceFileEntry>> ReadChangesAsync(string driveId, string rootId, DeltaState previous, DeltaReadResult result, CancellationToken ct)
    {
        var changed = new List<DriveItem>();
        string? deltaLink = null;
        try
        {
            var page = await Graph.Drives[driveId].Items["root"].Delta.WithUrl(previous.DeltaLink).GetAsDeltaGetResponseAsync(cancellationToken: ct);
            while (page != null)
            {
                changed.AddRange(page.Value ?? []);
                if (page.OdataDeltaLink != null) { deltaLink = page.OdataDeltaLink; break; }
                if (page.OdataNextLink == null) break;
                ct.ThrowIfCancellationRequested();
                page = await Graph.Drives[driveId].Items["root"].Delta.WithUrl(page.OdataNextLink).GetAsDeltaGetResponseAsync(cancellationToken: ct);
            }
        }
        catch (Microsoft.Graph.Models.ODataErrors.ODataError ex) when (ex.ResponseStatusCode is 410 or 404 or 400)
        {
            result.MustRestart = true;
            result.RestartReason = Loc.T("Delta_BookmarkExpired", ex.ResponseStatusCode);
            return [];
        }
        if (deltaLink == null) { result.MustRestart = true; result.RestartReason = Loc.T("Delta_NoBookmark"); return []; }

        // tolerate duplicate ids in a bookmark saved by an older version (last one wins)
        var nodes = previous.Nodes.GroupBy(n => n.Id, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Last(), StringComparer.Ordinal);
        var byId = changed.Where(c => c.Id != null).GroupBy(c => c.Id!).ToDictionary(g => g.Key, g => g.Last(), StringComparer.Ordinal);
        var pathCache = new Dictionary<string, string?>(StringComparer.Ordinal);

        // the path of an id under the selected item (null = not under it), from the new facts first, then from the saved tree
        string? PathOf(string id, int depth = 0)
        {
            if (id == rootId) return string.Empty;
            if (depth > 64) return null;
            if (pathCache.TryGetValue(id, out var cached)) return cached;
            string? name, parent;
            if (byId.TryGetValue(id, out var fresh)) { name = fresh.Name; parent = fresh.ParentReference?.Id; }
            else if (nodes.TryGetValue(id, out var known)) { name = known.Name; parent = known.Parent; }
            else { pathCache[id] = null; return null; }
            string? path = null;
            if (name != null && parent != null)
            {
                var parentPath = PathOf(parent, depth + 1);
                if (parentPath != null) path = parentPath.Length == 0 ? name : $"{parentPath}/{name}";
            }
            pathCache[id] = path;
            return path;
        }

        // folders that moved or were renamed: the path under the selected item before and after
        var before = new Dictionary<string, string?>(StringComparer.Ordinal);
        string? OldPathOf(string id)
        {
            if (id == rootId) return string.Empty;
            var chain = new List<string>();
            var cur = id;
            for (var i = 0; i < 64 && cur != null; i++)
            {
                if (cur == rootId) { chain.Reverse(); return string.Join('/', chain); }
                if (!nodes.TryGetValue(cur, out var n)) return null;
                chain.Add(n.Name);
                cur = n.Parent;
            }
            return null;
        }
        foreach (var item in byId.Values)
            if (item.Folder != null && item.Deleted == null && nodes.ContainsKey(item.Id!)) before[item.Id!] = OldPathOf(item.Id!);

        // Deletions, renames and moves of what an earlier run saw, worked out before the saved tree is updated below. An item inside a deleted
        // folder, or inside one that moved, is covered by that folder's own entry.
        foreach (var item in byId.Values)
        {
            if (item.Id == null || item.Root != null || item.Id == rootId || !nodes.TryGetValue(item.Id, out var known)) continue;
            if (OldPathOf(item.Id) is not { } oldPath) continue;   // it was outside the selected item already
            if (item.Deleted != null)
            {
                if (known.Parent is { } parent && byId.TryGetValue(parent, out var parentItem) && parentItem.Deleted != null) continue;
                result.SourceChanges.Add(new SourceChange(SourceChangeKind.Deleted, oldPath, string.Empty, known.Folder));
                continue;
            }
            var sameName   = item.Name == null || string.Equals(item.Name, known.Name, StringComparison.Ordinal);
            var sameParent = item.ParentReference?.Id == null || item.ParentReference.Id == known.Parent;
            if (sameName && sameParent) continue;
            var newPath = PathOf(item.Id);
            result.SourceChanges.Add(new SourceChange(newPath == null ? SourceChangeKind.MovedOut : SourceChangeKind.RenamedOrMoved, oldPath, newPath ?? string.Empty, known.Folder));
        }

        var knownBefore = nodes.Keys.ToHashSet(StringComparer.Ordinal);
        var entries = new List<SourceFileEntry>();
        foreach (var item in byId.Values)
        {
            ct.ThrowIfCancellationRequested();
            // the selected folder itself is listed whenever something inside it changes: it is not a new folder
            if (item.Id == null || item.Root != null || item.Id == rootId) continue;
            if (item.Deleted != null)
            {
                if (nodes.Remove(item.Id)) result.DeletedAtSource++;
                continue;
            }
            var path = PathOf(item.Id);
            var isFolder = item.Folder != null || item.Package != null;
            // keep the saved tree current for every item that is, or was, under the selected item
            if (path != null || nodes.ContainsKey(item.Id))
                nodes[item.Id] = new DeltaNode { Id = item.Id, Name = item.Name ?? string.Empty, Parent = item.ParentReference?.Id, Folder = isFolder };
            if (path == null) continue;   // not under the selected item
            if (isFolder)
            {
                if (before.TryGetValue(item.Id, out var old) && old != null && !string.Equals(old, path, StringComparison.Ordinal))
                    result.FolderMoves.Add($"{old} -> {path}");
                if (item.Package != null || !knownBefore.Contains(item.Id))
                    result.NewFolders.Add(new DeltaNewFolder(item.Id, item.Name ?? string.Empty, path, item.LastModifiedDateTime, item.CreatedDateTime,
                        GetIdentityEmail(item.CreatedBy?.User), GetIdentityEmail(item.LastModifiedBy?.User)));
                continue;
            }
            if (item.File == null) continue;
            await LearnIdentitiesAsync(item.CreatedBy?.User, item.LastModifiedBy?.User, driveId, item.Id);
            entries.Add(new SourceFileEntry(driveId, item.Id, item.Name ?? string.Empty, path, item.LastModifiedDateTime, item.Size,
                Created: item.CreatedDateTime, CreatedByEmail: GetIdentityEmail(item.CreatedBy?.User), ModifiedByEmail: GetIdentityEmail(item.LastModifiedBy?.User)));
        }
        // Reading the topmost new folder covers the ones inside it.
        var newPaths = result.NewFolders.Select(n => n.Path).ToHashSet(StringComparer.Ordinal);
        result.NewFolders.RemoveAll(n =>
        {
            for (var slash = n.Path.LastIndexOf('/'); slash > 0; slash = n.Path.LastIndexOf('/', slash - 1))
                if (newPaths.Contains(n.Path[..slash])) return true;
            return false;
        });
        result.Changed = entries.Count;
        result.NewState = new DeltaState { DeltaLink = deltaLink, RootId = rootId, Saved = DateTimeOffset.UtcNow, Nodes = nodes.Values.ToList() };
        return entries;
    }
}
