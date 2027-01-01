using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Xml.Linq;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// Runs saved jobs on a schedule through the Windows Task Scheduler: the app has no scheduler of its own. A task starts
// "SharePointSmartCopy.exe --run-job <name>" as the current user, by default only while that user is signed in to Windows.
//
// Tasks are registered as XML through the Task Scheduler's own COM interface, not schtasks.exe: its switches take dates in the PC's regional
// format, stop a run after 72 hours, refuse to start on battery and skip a missed run, and a password would be visible on its command line.
public static class JobScheduler
{
    public enum Frequency { Once, Daily, Weekly }

    private const string TaskFolder = "SharePointSmartCopy";
    private const int CreateOrUpdate = 6, LogonPassword = 1, LogonInteractiveToken = 3;

    public static string ExePath => Environment.ProcessPath ?? string.Empty;
    public static string CurrentUser => WindowsIdentity.GetCurrent().Name;

    // Creates (or replaces) the task. windowsPassword: also run while nobody is signed in (the Task Scheduler needs and keeps the password).
    // Returns null on success, else the Task Scheduler's own message.
    public static Task<string?> CreateAsync(string jobName, Frequency frequency, TimeOnly time, DayOfWeek day, DateOnly? onceDate, string? windowsPassword = null)
    {
        if (string.IsNullOrEmpty(ExePath)) return Task.FromResult<string?>(Loc.T("Job_ScheduleNoExe"));
        var unattended = !string.IsNullOrEmpty(windowsPassword);
        var xml = BuildXml(jobName, frequency, FirstStart(frequency, time, day, onceDate, DateTime.Now), day, unattended);
        return Task.Run(() =>
        {
            try
            {
                var root = Connect().GetFolder("\\");
                dynamic folder;
                try { folder = root.GetFolder(TaskFolder); }
                catch (Exception ex) when (IsNotFound(ex)) { folder = root.CreateFolder(TaskFolder, null); }
                folder.RegisterTask(SavedJobStore.FileSafe(jobName), xml, CreateOrUpdate, CurrentUser, unattended ? windowsPassword : null,
                    unattended ? LogonPassword : LogonInteractiveToken, null);
                return (string?)null;
            }
            catch (Exception ex) when (IsSchedulerProblem(ex)) { return ex.Message.Trim(); }
        });
    }

    public static Task<string?> DeleteAsync(string jobName) => Task.Run(() =>
    {
        try { Connect().GetFolder("\\" + TaskFolder).DeleteTask(SavedJobStore.FileSafe(jobName), 0); return (string?)null; }
        catch (Exception ex) when (IsNotFound(ex)) { return null; }   // it has no schedule
        catch (Exception ex) when (IsSchedulerProblem(ex)) { return ex.Message.Trim(); }
    });

    // The next run time in the user's own format, empty when there is none (a one-time task that already ran), or null when the job has no task.
    public static Task<string?> NextRunAsync(string jobName) => Task.Run(() =>
    {
        try
        {
            DateTime next = Connect().GetFolder("\\" + TaskFolder).GetTask(SavedJobStore.FileSafe(jobName)).NextRunTime;
            return next.Year < 2000 ? string.Empty : next.ToString("g", CultureInfo.CurrentCulture);   // "never" is a date in 1899
        }
        catch (Exception ex) when (IsSchedulerProblem(ex)) { return (string?)null; }
    });

    private static dynamic Connect()
    {
        var type = Type.GetTypeFromProgID("Schedule.Service") ?? throw new InvalidOperationException(Loc.T("Job_ScheduleNoStart"));
        dynamic service = Activator.CreateInstance(type) ?? throw new InvalidOperationException(Loc.T("Job_ScheduleNoStart"));
        service.Connect();
        return service;
    }

    private static bool IsNotFound(Exception ex) => ex is FileNotFoundException or DirectoryNotFoundException;
    private static bool IsSchedulerProblem(Exception ex) =>
        ex is COMException or IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException;

    // The first start is always ahead: a start in the past, together with "catch up missed runs", could start the job as soon as it is scheduled.
    private static DateTime FirstStart(Frequency frequency, TimeOnly time, DayOfWeek day, DateOnly? onceDate, DateTime now)
    {
        var start = (frequency == Frequency.Once && onceDate is { } date ? date : DateOnly.FromDateTime(now)).ToDateTime(time);
        if (frequency == Frequency.Once) return start;
        while (start <= now || (frequency == Frequency.Weekly && start.DayOfWeek != day)) start = start.AddDays(1);
        return start;
    }

    private static string BuildXml(string jobName, Frequency frequency, DateTime start, DayOfWeek day, bool unattended)
    {
        XNamespace ns = "http://schemas.microsoft.com/windows/2004/02/mit/task";
        XElement E(string name, params object[] content) => new(ns + name, content);

        var boundary = E("StartBoundary", start.ToString("s", CultureInfo.InvariantCulture));   // local time, always ISO
        var trigger = frequency switch
        {
            Frequency.Once  => E("TimeTrigger", boundary, E("Enabled", "true")),
            Frequency.Daily => E("CalendarTrigger", boundary, E("Enabled", "true"), E("ScheduleByDay", E("DaysInterval", "1"))),
            _               => E("CalendarTrigger", boundary, E("Enabled", "true"), E("ScheduleByWeek", E("DaysOfWeek", E(day.ToString())), E("WeeksInterval", "1"))),
        };
        return E("Task", new XAttribute("version", "1.2"),
            E("RegistrationInfo", E("Description", $"SharePoint Smart Copy: {jobName}")),
            E("Triggers", trigger),
            E("Principals", E("Principal", new XAttribute("id", "Author"),
                E("UserId", CurrentUser), E("LogonType", unattended ? "Password" : "InteractiveToken"), E("RunLevel", "LeastPrivilege"))),
            E("Settings",
                E("MultipleInstancesPolicy", "IgnoreNew"),
                E("DisallowStartIfOnBatteries", "false"),
                E("StopIfGoingOnBatteries", "false"),
                E("StartWhenAvailable", "true"),       // a run missed because the PC was off starts when it is back
                E("ExecutionTimeLimit", "PT0S"),       // no limit: a large copy can take days
                E("Enabled", "true")),
            E("Actions", new XAttribute("Context", "Author"),
                E("Exec", E("Command", ExePath), E("Arguments", $"--run-job \"{SavedJobStore.FileSafe(jobName)}\"")))).ToString();
    }
}
