using System.Diagnostics;
using System.Globalization;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// Runs saved jobs on a schedule through the Windows Task Scheduler (schtasks.exe): the app has no scheduler of its own. A task starts
// "SharePointSmartCopy.exe --run-job <name>" as the current user, only while that user is logged on (the sign-in needs the user's session).
public static class JobScheduler
{
    public enum Frequency { Once, Daily, Weekly }

    private static string TaskName(string jobName) => @"SharePointSmartCopy\" + SavedJobStore.FileSafe(jobName);

    public static string ExePath => Environment.ProcessPath ?? string.Empty;

    // Creates (or replaces) the task. Returns null on success, else schtasks' own message.
    public static async Task<string?> CreateAsync(string jobName, Frequency frequency, TimeOnly time, DayOfWeek day, DateOnly? onceDate)
    {
        if (string.IsNullOrEmpty(ExePath)) return Loc.T("Job_ScheduleNoExe");
        var args = new List<string> { "/Create", "/F", "/TN", TaskName(jobName), "/TR", $"\"{ExePath}\" --run-job \"{SavedJobStore.FileSafe(jobName)}\"", "/ST", time.ToString("HH:mm", CultureInfo.InvariantCulture), "/IT" };
        switch (frequency)
        {
            case Frequency.Once:
                args.AddRange(["/SC", "ONCE", "/SD", (onceDate ?? DateOnly.FromDateTime(DateTime.Today)).ToString("MM/dd/yyyy", CultureInfo.InvariantCulture)]);
                break;
            case Frequency.Daily:
                args.AddRange(["/SC", "DAILY"]);
                break;
            default:
                args.AddRange(["/SC", "WEEKLY", "/D", day.ToString()[..3].ToUpperInvariant()]);
                break;
        }
        var (code, text) = await RunAsync(args);
        return code == 0 ? null : text;
    }

    public static async Task<string?> DeleteAsync(string jobName)
    {
        var (code, text) = await RunAsync(["/Delete", "/F", "/TN", TaskName(jobName)]);
        return code == 0 ? null : text;
    }

    // The next run time as the Task Scheduler reports it, or null when the job has no scheduled task.
    public static async Task<string?> NextRunAsync(string jobName)
    {
        var (code, text) = await RunAsync(["/Query", "/TN", TaskName(jobName), "/FO", "LIST", "/V"]);
        if (code != 0) return null;
        foreach (var line in text.Split('\n'))
            if (line.StartsWith("Next Run Time", StringComparison.OrdinalIgnoreCase))
                return line[(line.IndexOf(':') + 1)..].Trim();
        return string.Empty;   // scheduled, time not readable
    }

    private static async Task<(int Code, string Text)> RunAsync(IEnumerable<string> args)
    {
        try
        {
            var psi = new ProcessStartInfo("schtasks.exe") { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false, CreateNoWindow = true };
            foreach (var a in args) psi.ArgumentList.Add(a);
            using var p = Process.Start(psi);
            if (p == null) return (-1, Loc.T("Job_ScheduleNoStart"));
            var output = await p.StandardOutput.ReadToEndAsync();
            var error  = await p.StandardError.ReadToEndAsync();
            await p.WaitForExitAsync();
            return (p.ExitCode, (output + error).Trim());
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { return (-1, ex.Message); }
    }
}
