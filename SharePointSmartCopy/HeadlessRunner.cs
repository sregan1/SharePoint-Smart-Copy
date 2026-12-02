using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy;

// The command line of the app: SharePointSmartCopy.exe --run-job "name" runs a saved job without showing the window and exits with a code;
// --list-jobs prints them. The same exe is used so the release stays one file. The run drives the real view model (see
// MainViewModel.RunSavedJobAsync), so its report and History entry are the ones a run from the window makes.
//
// Exit codes: 0 the job ran and nothing failed, 1 it ran and some items failed or were cancelled, 2 it could not run (job not found, a site
// could not be connected, an error), 3 the command line was not understood.
internal static class HeadlessRunner
{
    [DllImport("kernel32.dll")] private static extern bool AttachConsole(int processId);

    public static bool IsCommandLine(IReadOnlyList<string> args) =>
        args.Any(a => a.Equals("--run-job", StringComparison.OrdinalIgnoreCase) || a.Equals("--list-jobs", StringComparison.OrdinalIgnoreCase)
                      || a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase));

    // Called from App.OnStartup (on the UI thread, with the Application already created). Never returns to the caller's flow: the process exits.
    public static void Start(string[] args)
    {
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
        var name = Value("--run-job");
        if (string.IsNullOrWhiteSpace(name))
        {
            Console.WriteLine(Loc.T("Job_CliUsage"));
            return args.Any(a => a is "--help" or "-h") ? 0 : 3;
        }
        var job = SavedJobStore.Find(name);
        if (job == null) { Console.Error.WriteLine(Loc.T("Job_CliNotFound", name)); return 2; }

        Console.WriteLine(Loc.T("Job_CliStart", job.Name, MainViewModel.DescribeJob(job)));
        var vm = new MainViewModel();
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

        job.LastRun = DateTimeOffset.Now;
        job.LastResult = !summary.Ran ? Loc.T("Job_LastNotRun", summary.Problem ?? string.Empty)
            : Loc.T("Job_LastResult", summary.Success, summary.Failed, summary.Skipped);
        try { SavedJobStore.Save(job); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }

        Console.WriteLine(!summary.Ran
            ? Loc.T("Job_CliNotRun", summary.Problem ?? string.Empty)
            : Loc.T("Job_CliDone", summary.Success, summary.Failed, summary.Skipped, summary.Cancelled, Math.Round(summary.Duration.TotalMinutes, 1)));

        if (!args.Any(a => a.Equals("--no-notify", StringComparison.OrdinalIgnoreCase)))
            if (await JobNotifier.NotifyAsync(job, summary, vm.AuthService) is { } notifyProblem)
                Console.Error.WriteLine(Loc.T("Job_CliNotifyProblem", notifyProblem));

        return !summary.Ran ? 2 : summary.Clean ? 0 : 1;
    }
}
