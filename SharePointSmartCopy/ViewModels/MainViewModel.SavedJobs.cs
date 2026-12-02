using System.Globalization;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// What a saved job's run came to (the command line turns it into an exit code and a notification).
public sealed record SavedJobRunSummary(
    bool Ran, string? Problem, int Success, int Failed, int Skipped, int Cancelled, TimeSpan Duration, string SourceUrl, string TargetUrl)
{
    public bool Clean => Ran && Failed == 0 && Cancelled == 0;
}

// Partial class MainViewModel: saved jobs. Save the wizard's current setup as a job; load a job back into the wizard; or run one start to
// finish without a window (SharePointSmartCopy.exe --run-job). The run drives the same view model the wizard uses, so the copy, the report
// and the History entry are exactly what a run from the window would produce.
public partial class MainViewModel
{
    // Files and Site scope can be saved; a Library-scope run (tick libraries and lists in the tree) has no saved form yet.
    public bool CanSaveAsJob => (IsFilesScope && CopyJobs.Count > 0) || IsSiteScope;

    // The wizard's setup as it is now.
    public SavedJob BuildSavedJob(string name)
    {
        var job = new SavedJob
        {
            Name                    = name.Trim(),
            Scope                   = CopyScope,
            SourceUrl               = SourceUrl.Trim().TrimEnd('/'),
            TargetUrl               = TargetUrl.Trim().TrimEnd('/'),
            CopyMode                = CopyMode,
            OverwriteMode           = OverwriteMode,
            CopyVersions            = CopyVersions,
            CopyAllVersions         = CopyAllVersions,
            MaxVersions             = MaxVersions,
            MaxParallelCopies       = MaxParallelCopies,
            PreserveMetadata        = PreserveMetadata,
            CopyPermissions         = CopyPermissions,
            CopyCustomColumns       = CopyCustomColumns,
            AutoFixNames            = AutoFixNames,
            FixLinks                = FixLinks,
            CopySiteGroupMembers    = CopySiteGroupMembers,
            CopySiteAppearance      = CopySiteAppearance,
            IncrementalChanges      = IncrementalChanges,
            KeepVersionLabels       = KeepVersionLabels,
            SpeedLimitMb            = SpeedLimitMbText,
            WindowFrom              = RunWindowFromText,
            WindowTo                = RunWindowToText,
            FilterModifiedAfter     = FilterModifiedAfterText,
            FilterModifiedBefore    = FilterModifiedBeforeText,
            FilterIncludeExtensions = FilterIncludeExtensions,
            FilterExcludeExtensions = FilterExcludeExtensions,
            FilterMinSizeMb         = FilterMinSizeMb,
            FilterMaxSizeMb         = FilterMaxSizeMb,
            FilterCreatedBy         = FilterCreatedBy,
        };
        if (IsSiteScope)
        {
            if (SitePairs.Count > 1)
                foreach (var p in BuildRunSitePairs()) job.SitePairs.Add(new SavedJobPair { Source = p.SourceUrl, Target = p.TargetUrl, Content = p.Selection?.Libraries, ContentLists = p.Selection?.ListTitles?.ToList() });
            else
                job.SitePairs.Add(new SavedJobPair { Source = job.SourceUrl, Target = job.TargetUrl, Content = BuildRunSitePairs()[0].Selection?.Libraries, ContentLists = BuildRunSitePairs()[0].Selection?.ListTitles?.ToList() });
        }
        else
            job.Roots = BuildSavedRoots();
        return job;
    }

    private void ApplySavedJobOptions(SavedJob job)
    {
        CopyMode             = job.CopyMode;
        OverwriteMode        = job.OverwriteMode;
        CopyVersions         = job.CopyVersions;
        CopyAllVersions      = job.CopyAllVersions;
        MaxVersions          = job.MaxVersions;
        MaxParallelCopies    = job.MaxParallelCopies;
        PreserveMetadata     = job.PreserveMetadata;
        CopyPermissions      = job.CopyPermissions;
        CopyCustomColumns    = job.CopyCustomColumns;
        AutoFixNames         = job.AutoFixNames;
        FixLinks             = job.FixLinks;
        CopySiteGroupMembers = job.CopySiteGroupMembers;
        CopySiteAppearance = job.CopySiteAppearance;
        IncrementalChanges   = job.IncrementalChanges;
        KeepVersionLabels    = job.KeepVersionLabels;
        SpeedLimitMbText     = job.SpeedLimitMb;
        RunWindowFromText    = job.WindowFrom;
        RunWindowToText      = job.WindowTo;
        FilterModifiedAfterText  = job.FilterModifiedAfter;
        FilterModifiedBeforeText = job.FilterModifiedBefore;
        FilterIncludeExtensions  = job.FilterIncludeExtensions;
        FilterExcludeExtensions  = job.FilterExcludeExtensions;
        FilterMinSizeMb          = job.FilterMinSizeMb;
        FilterMaxSizeMb          = job.FilterMaxSizeMb;
        FilterCreatedBy          = job.FilterCreatedBy;
    }

    // Puts a saved job into the wizard: connects both sites and rebuilds the selection and options. Returns null when it is ready, else why not.
    public async Task<string?> ApplySavedJobAsync(SavedJob job)
    {
        if (IsCopying) return Loc.T("Job_AlreadyRunning");
        IsCopyComplete = false;
        ColumnMappings.Clear();
        CopyJobs.Clear();
        CopyScope = job.Scope;
        ApplySavedJobOptions(job);

        var firstPair = job.SitePairs.FirstOrDefault();
        SourceUrl = job.Scope == CopyScope.Site && firstPair != null ? firstPair.Source : job.SourceUrl;
        TargetUrl = job.Scope == CopyScope.Site && firstPair != null ? firstPair.Target : job.TargetUrl;

        _restoredSelections.Clear();
        foreach (var pair in job.SitePairs.Where(p => p.Content != null))
            _restoredSelections[pair.Source.TrimEnd('/')] = new ContentSelection { Libraries = new Dictionary<string, List<string>?>(pair.Content!, StringComparer.OrdinalIgnoreCase), ListTitles = pair.ContentLists == null ? null : new HashSet<string>(pair.ContentLists, StringComparer.OrdinalIgnoreCase) };

        await ConnectSourceCommand.ExecuteAsync(null);
        if (!SourceConnected) return Loc.T("Job_CouldNotConnect", SourceUrl, StatusMessage);
        await ConnectTargetCommand.ExecuteAsync(null);
        if (!TargetConnected) return Loc.T("Job_CouldNotConnect", TargetUrl, StatusMessage);

        if (job.Scope == CopyScope.Files)
        {
            if (job.Roots.Count == 0) return Loc.T("Job_NothingSelected");
            foreach (var j in await BuildJobsFromRootsAsync(job.Roots)) CopyJobs.Add(j);
        }
        else if (job.Scope == CopyScope.Site && job.SitePairs.Count > 1)
        {
            foreach (var pair in job.SitePairs.Skip(1))
            {
                var url = pair.Source.TrimEnd('/');
                var existing = AvailableSites.FirstOrDefault(s => s.Url.Equals(url, StringComparison.OrdinalIgnoreCase));
                if (existing != null) existing.IsChecked = true;
                else
                {
                    var choice = new SiteChoice { Title = SitePair.ShortUrl(url), Url = url, IsChecked = true };
                    choice.PropertyChanged += OnSiteChoiceChanged;
                    AvailableSites.Add(choice);
                }
                if (!string.IsNullOrWhiteSpace(pair.Target)) _csvTargets[url] = pair.Target.TrimEnd('/');
            }
            RebuildSitePairs();
            await CheckSitePairsAsync();
            if (!SitePairsReady()) return Loc.T("Job_TargetsNotReady");
        }
        return null;
    }

    // Runs a saved job from start to finish and waits until the copy and its metadata pass are done. No window is needed: the answers the
    // wizard would ask for (flagged names, missing user mapping) take their unattended defaults, i.e. flagged items are left out and the run goes on.
    public async Task<SavedJobRunSummary> RunSavedJobAsync(SavedJob job)
    {
        var started = DateTimeOffset.Now;
        SavedJobRunSummary Failed(string why) => new(false, why, 0, 0, 0, 0, DateTimeOffset.Now - started, job.SourceUrl, job.TargetUrl);
        try
        {
            if (await ApplySavedJobAsync(job) is { } problem) return Failed(problem);
            CurrentStep = 3;
            if (job.Scope == CopyScope.Site) await StartLibraryCopyAsync(); else await StartCopyAsync();
            // the metadata pass (folder dates, people, permissions) outlives the copy call
            var deadline = DateTimeOffset.Now.AddHours(12);
            while ((IsCopying || IsUpdatingMetadata) && DateTimeOffset.Now < deadline) await Task.Delay(1000);
            return new SavedJobRunSummary(true, null, SuccessCount, FailedCount, SkippedCount, CancelledCount, DateTimeOffset.Now - started, job.SourceUrl, job.TargetUrl);
        }
        catch (Exception ex)
        {
            DiagnosticsLog.WriteCrash("Saved job run", ex);
            return Failed(ex.Message);
        }
    }

    // A line for the job list and the report: "2 sites, copy if newer, 3 selected items".
    public static string DescribeJob(SavedJob j) =>
        j.Scope == CopyScope.Site
            ? Loc.T("Job_DescSite", Math.Max(1, j.SitePairs.Count), SitePair.ShortUrl(j.SourceUrl), SitePair.ShortUrl(j.TargetUrl))
            : Loc.T("Job_DescFiles", j.Roots.Count, SitePair.ShortUrl(j.SourceUrl), SitePair.ShortUrl(j.TargetUrl));
}
