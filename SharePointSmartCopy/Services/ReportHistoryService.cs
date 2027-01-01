using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

public static class ReportHistoryService
{
    // SPSC_REPORTS_DIR redirects the report store (used by the live test harness, so a test can never add to or prune the
    // real history, which keeps only 50 reports). Unset in normal use.
    private static readonly string ReportsDir =
        Environment.GetEnvironmentVariable("SPSC_REPORTS_DIR") is { Length: > 0 } overrideDir
            ? overrideDir
            : Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "SharePointSmartCopy", "Reports");

    // How many reports History keeps (Settings; 0 = all of them).
    public static int Keep { get; set; } = 50;

    // Names a run's files. Sorts by time; the end keeps two runs that start in the same second (two scheduled jobs) apart.
    public static string NewId(DateTimeOffset started) => $"{started:yyyyMMdd_HHmmss}_{Guid.NewGuid().ToString("N")[..6]}";

    private static readonly JsonSerializerOptions _options = new()
    {
        WriteIndented = true,
        Converters    = { new JsonStringEnumConverter() }
    };

    // The reports still being written.  Await it before reading History or ending the program.
    public static Task Pending { get; private set; } = Task.CompletedTask;

    // Writes a report (and its link report) without holding up the window, one after another.  Call it from the UI thread only.
    public static void SaveInBackground(SavedReport report, List<string>? linkLines, Action<bool> done)
    {
        var previous = Pending;
        Pending = Task.Run(async () =>
        {
            await previous.ConfigureAwait(false);
            try
            {
                if (linkLines != null) SaveLinkReport(report.Id, linkLines);
                done(Save(report));
            }
            catch (Exception ex) { DiagnosticsLog.WriteCrash("Saving a report", ex); }
        });
    }

    // Returns true when the report reached disk — callers that are about to discard another copy of
    // the same data (the crash journal) must only do so on true.
    public static bool Save(SavedReport report)
    {
        try
        {
            Directory.CreateDirectory(ReportsDir);
            // Written to a temp file and moved into place: a crash or a full disk part-way through used to leave a truncated report,
            // which LoadAll then skipped silently, so the run vanished from History.
            var finalPath = Path.Combine(ReportsDir, $"report_{report.Id}.json");
            var tmp = finalPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var stream = File.Create(tmp)) JsonSerializer.Serialize(stream, report, _options);
                File.Move(tmp, finalPath, overwrite: true);
            }
            catch
            {
                try { File.Delete(tmp); } catch { }
                throw;
            }
        }
        catch { return false; }

        try
        {
            // The oldest beyond the limit go, by filename (which sorts chronologically)
            if (Keep > 0) foreach (var old in Directory.GetFiles(ReportsDir, "report_*.json")
                                         .OrderByDescending(f => f)
                                         .Skip(Keep))
            {
                File.Delete(old);
                var oldLinks = Path.Combine(ReportsDir, "links_" + Path.GetFileNameWithoutExtension(old)["report_".Length..] + ".csv");
                if (File.Exists(oldLinks)) File.Delete(oldLinks);
            }
        }
        catch { /* pruning is non-critical */ }
        return true;
    }

    // Reads via a FileStream rather than File.ReadAllText: the latter decodes the whole file to a
    // UTF-16 string, which JsonSerializer then re-encodes back to UTF-8 bytes internally for its
    // reader — a redundant round-trip conversion, plus a large string allocation, for every file.
    // Deserializing straight from the stream skips both, which matters once report files reach
    // tens of MB (a 100,000+-item, pretty-printed Items array gets large fast).
    private static T? DeserializeFile<T>(string path)
    {
        using var stream = File.OpenRead(path);
        return JsonSerializer.Deserialize<T>(stream, _options);
    }

    public static List<SavedReport> LoadAll()
    {
        if (!Directory.Exists(ReportsDir)) return [];

        var result = new List<SavedReport>();
        foreach (var file in Directory.GetFiles(ReportsDir, "report_*.json")
                                      .OrderByDescending(f => f))
        {
            try
            {
                var r = DeserializeFile<SavedReport>(file);
                if (r != null) result.Add(r);
            }
            catch { /* skip corrupt files */ }
        }
        return result;
    }

    // See SavedReportSummary for why this exists instead of always using LoadAll: deserializing
    // into a type without an Items property makes System.Text.Json skip that (often huge) JSON
    // array instead of materializing it, which is what makes listing history fast.
    public static List<SavedReportSummary> LoadSummaries()
    {
        if (!Directory.Exists(ReportsDir)) return [];

        var result = new List<SavedReportSummary>();
        foreach (var file in Directory.GetFiles(ReportsDir, "report_*.json")
                                      .OrderByDescending(f => f))
        {
            try
            {
                var r = DeserializeFile<SavedReportSummary>(file);
                if (r != null) result.Add(r);
            }
            catch { /* skip corrupt files */ }
        }
        return result;
    }

    // Loads one report's full detail (including Items) by id — used lazily once a specific run is
    // selected, exported, or verified, rather than up front for every saved report.
    public static SavedReport? LoadFull(string id)
    {
        var path = Path.Combine(ReportsDir, $"report_{id}.json");
        if (!File.Exists(path)) return null;
        try { return DeserializeFile<SavedReport>(path); }
        catch { return null; }
    }

    // The link report of a run ("Fix links to copied content"), kept beside the run as a CSV the user can open.
    public static string LinkReportPath(string id) => Path.Combine(ReportsDir, $"links_{id}.csv");

    public static bool SaveLinkReport(string id, IEnumerable<string> lines)
    {
        try
        {
            Directory.CreateDirectory(ReportsDir);
            File.WriteAllLines(LinkReportPath(id), lines, new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            return true;
        }
        catch { return false; }
    }

    public static void Delete(string id)
    {
        try
        {
            var path = Path.Combine(ReportsDir, $"report_{id}.json");
            if (File.Exists(path)) File.Delete(path);
            var links = LinkReportPath(id);
            if (File.Exists(links)) File.Delete(links);
        }
        catch { /* non-critical */ }
    }
}
