using System.Globalization;
using System.IO;
using System.Text;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// One line per run: who ran what, when, from where to where, with which options, and how it ended. No file names. Kept on this PC in
// %APPDATA%\SharePointSmartCopy\Audit, one CSV per year, never deleted by the app; optionally also written to a second folder (a network
// share), where each PC and user has its own file. The header and the fixed values are English in every language, so the files can be combined.
public static class AuditLog
{
    // SPSC_AUDIT_DIR redirects the local copy (the live test harness uses it). Unset in normal use.
    private static readonly string LocalFolder = Environment.GetEnvironmentVariable("SPSC_AUDIT_DIR") is { Length: > 0 } overrideDir
        ? overrideDir
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "Audit");

    private const string Header = "RunId,Started,DurationSeconds,WindowsUser,Computer,SourceAccount,TargetAccount,StartedBy,Kind,Source,Target,Options,Copied,Failed,Skipped,Canceled,Result,Problem";

    // The saved job a run without a window belongs to; empty for a run started in the window.
    public static string JobName { get; set; } = string.Empty;

    // The second folder: what the administrator set, else the one in Settings.
    public static string FolderFromSettings { get; set; } = string.Empty;
    private static string SharedFolder => AdminPolicy.Current.AuditFolder.Length > 0 ? AdminPolicy.Current.AuditFolder : FolderFromSettings.Trim();

    public sealed record Entry
    {
        public required string RunId { get; init; }
        public required DateTimeOffset Started { get; init; }
        public TimeSpan Duration { get; init; }
        public string SourceAccount { get; init; } = string.Empty;
        public string TargetAccount { get; init; } = string.Empty;
        public required string Kind { get; init; }   // Files, Library, Site, Pages, Teams, Forms, Flows
        public string Source { get; init; } = string.Empty;
        public string Target { get; init; } = string.Empty;
        public string Options { get; init; } = string.Empty;
        public int Copied { get; init; }
        public int Failed { get; init; }
        public int Skipped { get; init; }
        public int Canceled { get; init; }
        public string Result { get; init; } = string.Empty;   // empty = worked out from the counts and the problem
        public string Problem { get; init; } = string.Empty;
    }

    private static readonly object Gate = new();

    // Returns null when the line is written everywhere it should be, else what could not be written.
    public static string? Write(Entry e)
    {
        string One(string s) => CsvReportExport.Field(s.ReplaceLineEndings(" "));
        string N(double v) => v.ToString("0", CultureInfo.InvariantCulture);
        var result = e.Result.Length > 0 ? e.Result : e.Problem.Length > 0 ? "Stopped" : e.Failed > 0 ? "Failures" : e.Canceled > 0 ? "Canceled" : "Clean";
        var line = string.Join(",", One(e.RunId), One(e.Started.ToString("yyyy-MM-dd HH:mm:ss zzz", CultureInfo.InvariantCulture)), N(e.Duration.TotalSeconds),
            One($@"{Environment.UserDomainName}\{Environment.UserName}"), One(Environment.MachineName), One(e.SourceAccount), One(e.TargetAccount),
            One(JobName.Length > 0 ? "Job: " + JobName : "Window"), One(e.Kind), One(e.Source), One(e.Target), One(e.Options),
            N(e.Copied), N(e.Failed), N(e.Skipped), N(e.Canceled), One(result), One(e.Problem));
        var year = e.Started.Year.ToString(CultureInfo.InvariantCulture);
        var problems = new List<string>();
        lock (Gate)
        {
            Append(LocalFolder, $"audit-{year}.csv");
            if (SharedFolder.Length > 0) Append(SharedFolder, $"audit-{year}-{Environment.MachineName}-{SavedJobStore.FileSafe(Environment.UserName)}.csv");
        }
        return problems.Count == 0 ? null : string.Join(" ", problems);

        void Append(string folder, string name)
        {
            for (var attempt = 1; ; attempt++)
            {
                try
                {
                    Directory.CreateDirectory(folder);
                    // Nobody else may write between the length check and the line: a scheduled run and the window can end at the same time.
                    using var stream = new FileStream(Path.Combine(folder, name), FileMode.OpenOrCreate, FileAccess.Write, FileShare.Read);
                    var isNew = stream.Length == 0;
                    stream.Seek(0, SeekOrigin.End);
                    using var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: isNew));
                    if (isNew) writer.WriteLine(Header);
                    writer.WriteLine(line);
                    return;
                }
                catch (IOException) when (attempt < 5) { Thread.Sleep(100 * attempt); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
                {
                    problems.Add(Loc.T("Audit_NotWritten", folder, ex.Message));
                    return;
                }
            }
        }
    }

    // Every year of this PC's log in one file. False when nothing has been recorded yet.
    public static bool Export(string path)
    {
        if (!Directory.Exists(LocalFolder)) return false;
        var lines = Directory.GetFiles(LocalFolder, "audit-*.csv").Order(StringComparer.OrdinalIgnoreCase).SelectMany(ReadShared).ToList();
        if (lines.Count == 0) return false;
        CsvReportExport.Save(path, Header, lines);
        return true;

        static List<string> ReadShared(string file)
        {
            using var reader = new StreamReader(new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), Encoding.UTF8);
            return reader.ReadToEnd().Split('\n').Select(l => l.TrimEnd('\r')).Skip(1).Where(l => l.Length > 0).ToList();
        }
    }
}
