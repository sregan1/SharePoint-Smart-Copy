using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// Saved copy jobs: one JSON file per job in %APPDATA%\SharePointSmartCopy\jobs. Written through a temporary file so a crash never leaves half a job.
public static class SavedJobStore
{
    internal static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Converters = { new JsonStringEnumConverter() },
    };

    // SPSC_JOBS_DIR redirects the store (the live test harness uses it, so a test never touches the real saved jobs). Unset in normal use.
    public static string Folder { get; } = Environment.GetEnvironmentVariable("SPSC_JOBS_DIR") is { Length: > 0 } overrideDir
        ? overrideDir
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "jobs");

    // A name that is safe as a file name (and as a Task Scheduler task name): letters, digits, space, dash, underscore, dot.
    public static string FileSafe(string name)
    {
        var chars = name.Trim().Select(c => char.IsLetterOrDigit(c) || c is ' ' or '-' or '_' or '.' ? c : '_').ToArray();
        var s = new string(chars).Trim('.', ' ');
        return s.Length == 0 ? "job" : s.Length > 80 ? s[..80] : s;
    }

    private static string PathFor(string name) => Path.Combine(Folder, FileSafe(name) + ".json");

    public static IReadOnlyList<SavedJob> LoadAll()
    {
        var jobs = new List<SavedJob>();
        try
        {
            if (!Directory.Exists(Folder)) return jobs;
            foreach (var file in Directory.EnumerateFiles(Folder, "*.json"))
            {
                try { if (JsonSerializer.Deserialize<SavedJob>(File.ReadAllText(file), Json) is { } job && job.Name.Length > 0) jobs.Add(job); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { /* one unreadable file never hides the others */ }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        return jobs.OrderBy(j => j.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
    }

    // By the name as the user typed it (case-insensitive), or the file-safe form of it.
    public static SavedJob? Find(string name) =>
        LoadAll().FirstOrDefault(j => j.Name.Equals(name.Trim(), StringComparison.CurrentCultureIgnoreCase)
                                      || FileSafe(j.Name).Equals(FileSafe(name), StringComparison.OrdinalIgnoreCase));

    // Writes how a run ended into the job as it is on disk now: its notifications may have been changed while it ran.
    public static void SaveLastRun(SavedJob ran)
    {
        if (Find(ran.Name) is not { } stored) return;   // deleted while it ran: it stays deleted
        (stored.LastRun, stored.LastResult, stored.LastOutcome, stored.CertificateNotices) = (ran.LastRun, ran.LastResult, ran.LastOutcome, ran.CertificateNotices);
        Save(stored);
    }

    public static void Save(SavedJob job)
    {
        Directory.CreateDirectory(Folder);
        var path = PathFor(job.Name);
        var tmp  = path + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(job, Json));
        File.Move(tmp, path, overwrite: true);
    }

    public static void Delete(string name)
    {
        try { File.Delete(PathFor(name)); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }
}
