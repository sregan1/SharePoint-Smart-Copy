using System.Collections.Concurrent;
using System.IO;
using System.Text.Json;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Teams;

// Remembers which target team and channels a source team was copied to, so a second run of the same copy resumes
// into them instead of creating a duplicate team. Lives next to settings.json in %APPDATA%\SharePointSmartCopy.
// Keyed by "source team id" + "target account" (the same team can be copied to more than one place).
public static class TeamsIdMapStore
{
    public sealed class TeamMap
    {
        public string TargetTeamId { get; set; } = "";
        public string TargetName { get; set; } = "";
        public DateTimeOffset CopiedAt { get; set; }
        // Address of the operation that is still creating the team; null once Teams reported it finished.
        public string? PendingOperation { get; set; }
        // True from the moment a chat's import starts until its people were given the imported history; HistoryShared holds the ones who have it.
        public bool HistoryPending { get; set; }
        public ConcurrentDictionary<string, bool> HistoryShared { get; set; } = new(StringComparer.OrdinalIgnoreCase);
        // source channel id -> target channel id
        public ConcurrentDictionary<string, string> Channels { get; set; } = new(StringComparer.Ordinal);
        // source channel id -> true once its files were copied (so a resume does not copy them again)
        public ConcurrentDictionary<string, bool> FilesDone { get; set; } = new(StringComparer.Ordinal);
        // source channel (or chat) id -> true once its messages were imported and its migration completed
        public ConcurrentDictionary<string, bool> MessagesDone { get; set; } = new(StringComparer.Ordinal);
        // source channel (or chat) id -> true once its migration mode was started (a later start takes no date)
        public ConcurrentDictionary<string, bool> MessagesStarted { get; set; } = new(StringComparer.Ordinal);
        // source channel (or chat) id -> true once its migration was completed (people can post in it again). Started but not completed
        // means the thread is still in import mode and locked, which is what a copy that stopped part-way leaves behind.
        public ConcurrentDictionary<string, bool> MessagesCompleted { get; set; } = new(StringComparer.Ordinal);
        // source channel (or chat) id -> everything posted up to this moment was imported, so an update only has to look at what came later
        public ConcurrentDictionary<string, DateTimeOffset> MessagesUntil { get; set; } = new(StringComparer.Ordinal);
        // source channel id -> true once the members of a private or shared channel were all added
        public ConcurrentDictionary<string, bool> ChannelMembersDone { get; set; } = new(StringComparer.Ordinal);
        // source message id -> imported message id, so the replies of an already imported message can still be added
        public ConcurrentDictionary<string, string> Messages { get; set; } = new(StringComparer.Ordinal);

        // Nothing left to do for this thread. A map saved by an earlier version can say "done" for a thread that was never unlocked
        // (MessagesCompleted is then an explicit false; it is absent in maps older than that flag, which are taken at their word).
        public bool IsThreadFinished(string threadId)
            => MessagesDone.GetValueOrDefault(threadId) && !(MessagesCompleted.TryGetValue(threadId, out var completed) && !completed);
    }

    public static string DefaultPath { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "SharePointSmartCopy", "teams-id-map.json");

    private static readonly JsonSerializerOptions Json = new() { WriteIndented = true };
    private static readonly object Gate = new();

    private static string Key(string sourceTeamId, string? targetAccount) =>
        sourceTeamId + "|" + (targetAccount ?? "").Trim().ToLowerInvariant();

    // The map holds every team's resume data in ONE file, and Save/Forget read-modify-write it. Besides the in-process lock, a named
    // mutex makes a second copy of the app take turns too (two writers would overwrite each other's teams).
    private static T WithGate<T>(Func<T> action)
    {
        lock (Gate)
        {
            using var gate = new Mutex(false, @"Local\SharePointSmartCopy.TeamsIdMap");
            var held = false;
            try
            {
                try { held = gate.WaitOne(TimeSpan.FromSeconds(10)); }
                catch (AbandonedMutexException) { held = true; }   // the other process died holding it: the file is still ours to write
                if (!held) throw new IOException(Loc.T("Teams_MapInUse"));
                return action();
            }
            finally { if (held) gate.ReleaseMutex(); }
        }
    }

    public static TeamMap? Find(string sourceTeamId, string? targetAccount, string? path = null)
        => WithGate(() => ReadForWrite(path ?? DefaultPath).GetValueOrDefault(Key(sourceTeamId, targetAccount)));

    // Writes the whole map for one team (the caller mutates a TeamMap and saves it after each step, so a crash loses at most one step).
    public static void Save(string sourceTeamId, string? targetAccount, TeamMap map, string? path = null)
        => WithGate<object?>(() =>
        {
            path ??= DefaultPath;
            PruneFinishedThreads(map);
            var all = ReadForWrite(path);
            all[Key(sourceTeamId, targetAccount)] = map;
            Write(path, all);
            return null;
        });

    public static void Forget(string sourceTeamId, string? targetAccount, string? path = null)
        => WithGate<object?>(() =>
        {
            path ??= DefaultPath;
            var all = ReadForWrite(path);
            if (all.Remove(Key(sourceTeamId, targetAccount))) Write(path, all);
            return null;
        });

    // The imported-message ids of a thread are only needed to place the replies of a thread that is still being imported. Once a thread
    // is done (MessagesDone), a resume skips it entirely, so its ids are dropped: the file otherwise grew with every message ever imported
    // (megabytes at 100,000 messages) and every save rewrote all of it. The key of an id is "<thread id>|<message id>".
    private static void PruneFinishedThreads(TeamMap map)
    {
        var done = map.MessagesDone.Where(kv => map.IsThreadFinished(kv.Key)).Select(kv => kv.Key + "|").ToList();
        if (done.Count == 0 || map.Messages.IsEmpty) return;
        foreach (var key in map.Messages.Keys)
            if (done.Any(prefix => key.StartsWith(prefix, StringComparison.Ordinal)))
                map.Messages.TryRemove(key, out _);
    }

    private static void Write(string path, Dictionary<string, TeamMap> all)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var tmp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(tmp, JsonSerializer.Serialize(all, Json));
            File.Move(tmp, path, overwrite: true);
        }
        catch
        {
            try { File.Delete(tmp); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* best effort */ }
            throw;
        }
    }

    // Reads the map for a caller that may write it back. A file that is only LOCKED right now (antivirus, OneDrive, another process)
    // is retried and then reported as an error: reading it as empty and writing that back replaced every other team's resume data with
    // just the current team, so a re-run created duplicate teams. A file that is really damaged is moved aside (kept for repair) and
    // the copy starts from an empty map; a damaged map must never block a copy.
    private static Dictionary<string, TeamMap> ReadForWrite(string path)
    {
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                if (!File.Exists(path)) return new(StringComparer.Ordinal);
                try
                {
                    return JsonSerializer.Deserialize<Dictionary<string, TeamMap>>(File.ReadAllText(path)) ?? new(StringComparer.Ordinal);
                }
                catch (JsonException)
                {
                    try { File.Move(path, path + ".corrupt-" + DateTime.Now.ToString("yyyyMMdd-HHmmss"), overwrite: true); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* best effort */ }
                    return new(StringComparer.Ordinal);
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 4) { Thread.Sleep(250 * attempt); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { throw new IOException(Loc.T("Teams_MapInUse"), ex); }
        }
    }
}
