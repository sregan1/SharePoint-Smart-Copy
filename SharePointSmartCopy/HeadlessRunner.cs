using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy;

// The command line of the app: SharePointSmartCopy.exe --run-job "name" runs a saved job without showing the window and exits with a code;
// --run-jobs "a" "b" runs several, one after another; --check-job "name" looks up everything a job names without copying; --list-jobs prints them. The same exe is used so the release stays one file. The run drives the real view model (see
// MainViewModel.RunSavedJobAsync), so its report and History entry are the ones a run from the window makes.
//
// Exit codes: 0 the job ran and nothing failed, 1 it ran and some items failed or were cancelled or it broke off part-way, 2 it could not run (job not found, a site
// could not be connected, a sign-in window would be needed, the same job is already running, an error), 3 the command line was not understood.
internal static class HeadlessRunner
{
    [DllImport("kernel32.dll")] private static extern bool AttachConsole(int processId);

    // True while a command line run is going on: nothing may wait for someone to click.
    public static bool IsRunning { get; private set; }
    private static SavedJob? _job;
    private static Mutex? _jobLock;   // held until the process ends

    public static bool IsCommandLine(IReadOnlyList<string> args) =>
        args.Any(a => a.Equals("--run-job", StringComparison.OrdinalIgnoreCase) || a.Equals("--list-jobs", StringComparison.OrdinalIgnoreCase)
                      || a.Equals("--run-jobs", StringComparison.OrdinalIgnoreCase) || a.Equals("--check-job", StringComparison.OrdinalIgnoreCase)
                      || a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase));

    // Called from App.OnStartup (on the UI thread, with the Application already created). Never returns to the caller's flow: the process exits.
    public static void Start(string[] args)
    {
        IsRunning = true;
        AttachConsole(-1);   // -1 = the console of the process that started this exe (cmd, PowerShell, the Task Scheduler has none)
        Application.Current.ShutdownMode = ShutdownMode.OnExplicitShutdown;
        Application.Current.Dispatcher.BeginInvoke(async () =>
        {
            int code;
            try { code = await RunAsync(args); }
            catch (Exception ex) { DiagnosticsLog.WriteCrash("Command line", ex); Console.Error.WriteLine(ex.Message); code = 2; }
            DiagnosticsLog.FlushAll();
            Environment.Exit(code);
        });
    }

    // An exception that would have shown a message box in the window: the run cannot be trusted any more, so it is recorded, whoever asked is
    // told, and the process ends with the "could not run" code.
    public static void EndAfterCrash(Exception ex)
    {
        if (Interlocked.Exchange(ref _crashed, 1) != 0) return;
        try
        {
            Console.Error.WriteLine(ex.Message);
            if (_job is { } job)
            {
                var summary = new SavedJobRunSummary(false, ex.Message, 0, 0, 0, 0, TimeSpan.Zero, job.SourceUrl, job.TargetUrl);
                WindowsEventLog.Write(WindowsEventLog.Id.Crashed, JobNotifier.Title(job, summary) + "\n" + JobNotifier.Body(job, summary));
                Audit(job, _started, "Crashed", ex.Message);
                job.LastRun = DateTimeOffset.Now;
                job.LastResult = Loc.T("Job_LastNotRun", ex.Message);
                job.LastOutcome = "NotRun";
                SavedJobStore.SaveLastRun(job);
                if (_notify) Task.Run(() => JobNotifier.NotifyAsync(job, summary, _auth)).Wait(TimeSpan.FromSeconds(40));
            }
        }
        catch (Exception) { /* the exit code still says what happened */ }
        DiagnosticsLog.FlushAll();
        Environment.Exit(2);
    }
    private static int _crashed;
    private static bool _notify;
    private static AuthService? _auth;
    private static DateTimeOffset _started;

    // A run that never got as far as a report still belongs in the audit log.
    private static void Audit(SavedJob job, DateTimeOffset started, string result, string problem) => AuditLog.Write(new AuditLog.Entry
    {
        RunId = ReportHistoryService.NewId(started), Started = started, Duration = DateTimeOffset.Now - started, Kind = job.Scope.ToString(),
        Source = job.SourceUrl, Target = job.TargetUrl, Result = result, Problem = problem,
    });

    private static int CouldNotRun(string text)
    {
        Console.Error.WriteLine(text);
        WindowsEventLog.Write(WindowsEventLog.Id.CouldNotRun, text);
        return 2;
    }

    // One run of a job at a time, whichever way it was started. Global: a scheduled task can run in another Windows session of the same user.
    private static bool TryLockJob(SavedJob job)
    {
        var user = System.Security.Principal.WindowsIdentity.GetCurrent().User?.Value ?? Environment.UserName;
        var id = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes($"{user}|{SavedJobStore.Folder}|{SavedJobStore.FileSafe(job.Name)}".ToLowerInvariant()));
        try
        {
            _jobLock = new Mutex(false, @"Global\SharePointSmartCopy-job-" + Convert.ToHexString(id)[..32]);
            return _jobLock.WaitOne(0);
        }
        catch (AbandonedMutexException) { return true; }   // an earlier run was ended by force
        catch (UnauthorizedAccessException) { return false; }   // it exists and belongs to a run with other rights
    }

    // One process per job, one at a time: each run is the same as when it is started alone. A job that fails does not keep the next from running.
    // Exits with the worst of the codes.
    private static async Task<int> RunSeveralAsync(List<string> names, List<string> options)
    {
        if (names.Count == 0 || string.IsNullOrEmpty(JobScheduler.ExePath)) { Console.Error.WriteLine(Loc.T("Job_CliUsageSeveral")); return 3; }
        var worst = 0;
        foreach (var name in names)
        {
            var start = new System.Diagnostics.ProcessStartInfo(JobScheduler.ExePath) { UseShellExecute = false };
            foreach (var a in (string[])["--run-job", name, .. options]) start.ArgumentList.Add(a);
            try
            {
                using var run = System.Diagnostics.Process.Start(start)!;
                await run.WaitForExitAsync();
                worst = Math.Max(worst, run.ExitCode is >= 0 and <= 3 ? run.ExitCode : 2);   // anything else: it was ended by force
            }
            catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { worst = Math.Max(worst, CouldNotRun(ex.Message)); }
        }
        return worst;
    }

    // Prints what is wrong, one line each. 0 = everything was found, 2 = the job could not run as it is.
    private static async Task<int> CheckAsync(string name, string[] args)
    {
        var job = SavedJobStore.Find(name);
        AuthService.AllowPrompts = args.Any(a => a.Equals("--sign-in", StringComparison.OrdinalIgnoreCase));
        AppSettings.ReadOnly = true;
        IReadOnlyList<string> problems = job == null ? [Loc.T("Job_CliNotFound", name)] : await new MainViewModel().CheckSavedJobAsync(job);
        var text = problems.Count == 0 ? Loc.T("Job_CheckOk") : string.Join(Environment.NewLine, problems);
        if (Console.IsOutputRedirected)
        {
            // the saved jobs window reads this: UTF-8 whatever the PC's console uses
            using var to = Console.OpenStandardOutput();
            await to.WriteAsync(System.Text.Encoding.UTF8.GetBytes(text));
        }
        else Console.WriteLine(text);
        return problems.Count == 0 ? 0 : 2;
    }

    private static async Task<int> RunAsync(string[] args)
    {
        string? Value(string name) { var i = Array.FindIndex(args, a => a.Equals(name, StringComparison.OrdinalIgnoreCase)); return i >= 0 && i + 1 < args.Length ? args[i + 1] : null; }

        if (args.Any(a => a.Equals("--list-jobs", StringComparison.OrdinalIgnoreCase)))
        {
            var jobs = SavedJobStore.LoadAll();
            if (jobs.Count == 0) Console.WriteLine(Loc.T("Job_CliNone"));
            foreach (var j in jobs) Console.WriteLine($"{j.Name}  |  {MainViewModel.DescribeJob(j)}" + (j.LastRun is { } lr ? $"  |  {lr:g}: {j.LastResult}" : string.Empty));
            return 0;
        }
        if (Array.FindIndex(args, a => a.Equals("--run-jobs", StringComparison.OrdinalIgnoreCase)) is >= 0 and var several)
            return await RunSeveralAsync(args[(several + 1)..].TakeWhile(a => !a.StartsWith("--")).ToList(), args.Where(a => a.Equals("--sign-in", StringComparison.OrdinalIgnoreCase) || a.Equals("--no-notify", StringComparison.OrdinalIgnoreCase)).ToList());
        if (Value("--check-job") is { } toCheck) return await CheckAsync(toCheck, args);
        var name = Value("--run-job");
        if (string.IsNullOrWhiteSpace(name))
        {
            Console.WriteLine(Loc.T("Job_CliUsage"));
            Console.WriteLine(Loc.T("Job_CliUsageSignIn"));
            Console.WriteLine(Loc.T("Job_CliUsageSeveral"));
            Console.WriteLine(Loc.T("Job_CliUsageCheck"));
            return args.Any(a => a is "--help" or "-h") ? 0 : 3;
        }
        var job = SavedJobStore.Find(name);
        if (job == null) return CouldNotRun(Loc.T("Job_CliNotFound", name));

        if (!TryLockJob(job)) return CouldNotRun(Loc.T("Job_CliNotRun", Loc.T("Job_SameJobRunning", job.Name)));

        // --sign-in: someone is there to answer a sign-in window ("Run in background now" passes it). A scheduled run never shows one.
        AuthService.AllowPrompts = args.Any(a => a.Equals("--sign-in", StringComparison.OrdinalIgnoreCase));
        AppSettings.ReadOnly = true;   // the job's sites and options must not become what the window opens with
        _job = job;
        _started = DateTimeOffset.Now;
        AuditLog.JobName = job.Name;
        _notify = !args.Any(a => a.Equals("--no-notify", StringComparison.OrdinalIgnoreCase));

        Console.WriteLine(Loc.T("Job_CliStart", job.Name, MainViewModel.DescribeJob(job)));
        WindowsEventLog.Write(WindowsEventLog.Id.Started, Loc.T("Job_CliStart", job.Name, MainViewModel.DescribeJob(job)));
        var vm = new MainViewModel();
        _auth = vm.AuthService;
        var lastLine = string.Empty;
        vm.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName is nameof(MainViewModel.ActivityText) or nameof(MainViewModel.StatusMessage))
            {
                var text = e.PropertyName == nameof(MainViewModel.ActivityText) ? vm.ActivityText : vm.StatusMessage;
                var line = (text ?? string.Empty).Split('\n').LastOrDefault(l => l.Trim().Length > 0)?.Trim() ?? string.Empty;
                if (line.Length > 0 && line != lastLine) { lastLine = line; Console.WriteLine(line); }
            }
        };

        var summary = await vm.RunSavedJobAsync(job);
        // the event log does not get the names of failed items, whatever the job's message holds
        var certificates = vm.ExpiringCertificates();
        summary = summary with { Notes = [.. summary.Notes, .. certificates.Select(c => c.Text)] };
        WindowsEventLog.Write(!summary.Ran ? WindowsEventLog.Id.CouldNotRun : summary.Clean ? WindowsEventLog.Id.Finished : WindowsEventLog.Id.FinishedWithProblems,
            JobNotifier.Title(job, summary) + "\n" + JobNotifier.Body(job, summary with { FirstFailures = [] }));
        foreach (var c in certificates) { Console.WriteLine(c.Text); WindowsEventLog.Write(WindowsEventLog.Id.CertificateExpiring, c.Text); }
        if (!summary.Ran) Audit(job, _started, "NotRun", summary.Problem ?? string.Empty);

        job.LastRun = DateTimeOffset.Now;
        job.LastResult = !summary.Ran ? Loc.T("Job_LastNotRun", summary.Problem ?? string.Empty)
            : Loc.T("Job_LastResult", summary.Success, summary.Failed, summary.Skipped) + (summary.Problem == null ? string.Empty : " " + summary.Problem);
        job.LastOutcome = !summary.Ran ? "NotRun" : summary.Clean ? "Clean" : "Problems";
        try { SavedJobStore.SaveLastRun(job); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }

        Console.WriteLine(!summary.Ran
            ? Loc.T("Job_CliNotRun", summary.Problem ?? string.Empty)
            : Loc.T("Job_CliDone", summary.Success, summary.Failed, summary.Skipped, summary.Cancelled, Math.Round(summary.Duration.TotalMinutes, 1)));
        if (summary.Ran && summary.Problem != null) Console.Error.WriteLine(summary.Problem);

        if (_notify)
        {
            // A job that only reports problems still tells once at each step (60, 30, 7 days left, expired) that its certificate runs out.
            var news = certificates.Where(c => !job.CertificateNotices.TryGetValue(c.Thumbprint, out var step) || c.Step < step).ToList();
            if (await JobNotifier.NotifyAsync(job, summary, vm.AuthService, news.Count > 0) is { } notifyProblem)
                Console.Error.WriteLine(Loc.T("Job_CliNotifyProblem", notifyProblem));
            else if (news.Count > 0)
            {
                foreach (var c in news) job.CertificateNotices[c.Thumbprint] = c.Step;
                try { SavedJobStore.SaveLastRun(job); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
        }

        return !summary.Ran ? 2 : summary.Clean ? 0 : 1;
    }
}
