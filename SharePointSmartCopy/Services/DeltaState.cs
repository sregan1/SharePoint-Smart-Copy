using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// "Copy only what changed since the last run": what a copy relationship (one selected item, copied to one place) remembers between runs.
// DeltaLink is Microsoft Graph's change-tracking bookmark for the source library (it returns only what changed after it). Nodes is the
// part of the source tree under the selected item as the last clean run saw it (id, name, parent), so a changed file's path can be worked
// out, because Graph's change list for SharePoint carries ids and parents but no paths.
public sealed class DeltaState
{
    public string DeltaLink { get; set; } = string.Empty;
    public string RootId { get; set; } = string.Empty;
    public DateTimeOffset Saved { get; set; }
    public List<DeltaNode> Nodes { get; set; } = [];
}

public sealed class DeltaNode
{
    [JsonPropertyName("i")] public string Id { get; set; } = string.Empty;
    [JsonPropertyName("n")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("p")] public string? Parent { get; set; }
    [JsonPropertyName("f")] public bool Folder { get; set; }
}

public static class DeltaStateStore
{
    private static readonly string Folder = Environment.GetEnvironmentVariable("SPSC_DELTA_DIR") is { Length: > 0 } overrideDir
        ? overrideDir
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "Delta");

    // One state per source item, target place and filter: the same selection copied somewhere else, or with other rules, starts from nothing
    // (files an earlier filter left out are not in the change list, so they would never be copied). Without a filter the key is the one
    // earlier versions used, so existing bookmarks stay valid.
    public static string KeyFor(CopyJob job, string targetFolderPath, CopyFilter? filter = null)
    {
        var text = $"{job.SourceDriveId}|{job.SourceItemId}|{job.TargetDriveId}|{job.TargetParentItemId}|{targetFolderPath}|{job.SourceName}|{job.IsLibrary}".ToLowerInvariant();
        if (filter is { IsEmpty: false })
            text += "|" + string.Join("|", filter.ModifiedAfter?.UtcTicks, filter.ModifiedBefore?.UtcTicks, filter.MinSizeBytes, filter.MaxSizeBytes,
                string.Join(",", (filter.IncludeExtensions ?? []).Order(StringComparer.Ordinal)), string.Join(",", (filter.ExcludeExtensions ?? []).Order(StringComparer.Ordinal)),
                filter.CreatedBy?.Trim().ToLowerInvariant());
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..32];
    }

    private static string PathFor(string key) => Path.Combine(Folder, key + ".json");

    public static DeltaState? Load(string key)
    {
        try
        {
            var path = PathFor(key);
            if (!File.Exists(path)) return null;
            using var stream = File.OpenRead(path);
            var state = JsonSerializer.Deserialize<DeltaState>(stream);
            return state is { DeltaLink.Length: > 0 } ? state : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return null; }
    }

    public static bool Save(string key, DeltaState state)
    {
        try
        {
            Directory.CreateDirectory(Folder);
            var path = PathFor(key);
            var tmp = path + ".tmp";
            using (var stream = File.Create(tmp)) JsonSerializer.Serialize(stream, state);
            File.Move(tmp, path, overwrite: true);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
    }

    public static void Delete(string key)
    {
        try { File.Delete(PathFor(key)); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }
}

public sealed record DeltaNewFolder(string Id, string Name, string Path, DateTimeOffset? Modified, DateTimeOffset? Created, string? CreatedByEmail, string? ModifiedByEmail);

public enum SourceChangeKind { Deleted, RenamedOrMoved, MovedOut }

// Something the copy does not repeat at the target: it is only reported. Paths are relative to the selected item.
public sealed record SourceChange(SourceChangeKind Kind, string OldPath, string NewPath, bool Folder);

// What a delta read found, besides the changed files.
public sealed class DeltaReadResult
{
    public DeltaState? NewState { get; set; }
    public int Changed { get; set; }
    public int DeletedAtSource { get; set; }
    public List<string> FolderMoves { get; } = [];
    public List<SourceChange> SourceChanges { get; } = [];
    // Folders that were not under the selected item at the last run (created, or moved in from elsewhere in the library) and packages such as
    // OneNote notebooks. A folder that moves in is listed without its contents, so the caller reads these in full.
    public List<DeltaNewFolder> NewFolders { get; } = [];
    // The saved bookmark could not be used (expired, or the source library changed): the caller falls back to a full read.
    public bool MustRestart { get; set; }
    public string? RestartReason { get; set; }
}
