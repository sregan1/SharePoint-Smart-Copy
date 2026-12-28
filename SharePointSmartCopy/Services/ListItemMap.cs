using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace SharePointSmartCopy.Services;

// Which target item each source item of a list was copied to, kept between runs, so a rerun updates the right item even when titles repeat,
// change, or belong to an item that was deleted. Item numbers only, one file per source and target list in
// %APPDATA%\SharePointSmartCopy\ListItems. SharePoint never reuses an item number, and a list that is made again has a new id.
public sealed class ListItemMap
{
    // SPSC_LISTITEMS_DIR redirects the store (the live test harness uses it). Unset in normal use.
    private static string Folder => Environment.GetEnvironmentVariable("SPSC_LISTITEMS_DIR") is { Length: > 0 } overrideDir
        ? overrideDir
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "ListItems");

    private readonly string _path;
    private readonly Dictionary<string, string> _targets;   // source item id -> target item id
    private readonly HashSet<string> _new = [];
    private int _unsaved;

    private ListItemMap(string path, Dictionary<string, string> targets) { _path = path; _targets = targets; }

    public static ListItemMap Open(string sourceSite, string sourceListId, string targetSite, string targetListId)
    {
        static string Id(string id) => id.Trim('{', '}');
        var key = $"{sourceSite.TrimEnd('/')}|{Id(sourceListId)}|{targetSite.TrimEnd('/')}|{Id(targetListId)}".ToLowerInvariant();
        var path = Path.Combine(Folder, Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(key)))[..32] + ".json");
        return new ListItemMap(path, Read(path));
    }

    private static Dictionary<string, string> Read(string path)
    {
        try { return File.Exists(path) ? JsonSerializer.Deserialize<Dictionary<string, string>>(File.ReadAllText(path)) ?? [] : []; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return []; }
    }

    public string? TargetOf(string sourceItemId) => _targets.GetValueOrDefault(sourceItemId);

    // Target items that are the copy of some source item, also of one that is no longer at the source: a title never matches these.
    public HashSet<string> ClaimedTargets() => [.. _targets.Values];

    public void Set(string sourceItemId, string targetItemId)
    {
        if (_targets.GetValueOrDefault(sourceItemId) == targetItemId) return;
        _targets[sourceItemId] = targetItemId;
        _new.Add(sourceItemId);
        if (++_unsaved >= 200) Save();   // a run that is ended by force loses little
    }

    public bool Save()
    {
        if (_new.Count == 0) return true;
        try
        {
            Directory.CreateDirectory(Folder);
            // another run of the same lists may have saved since this one started
            var merged = Read(_path);
            foreach (var id in _new) merged[id] = _targets[id];
            var tmp = _path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(merged));
            File.Move(tmp, _path, overwrite: true);
            _unsaved = 0;
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { _unsaved = 0; return false; }
    }
}
