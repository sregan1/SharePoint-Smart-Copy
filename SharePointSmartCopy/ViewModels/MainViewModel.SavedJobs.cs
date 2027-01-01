using System.Globalization;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// What a saved job's run came to (the command line turns it into an exit code and a notification).
public sealed record SavedJobRunSummary(
    bool Ran, string? Problem, int Success, int Failed, int Skipped, int Cancelled, TimeSpan Duration, string SourceUrl, string TargetUrl)
{
    // Ran with a Problem: the run started and then broke off, so what it did copy is counted but it is never clean.
    public bool Clean => Ran && Problem == null && Failed == 0 && Cancelled == 0;
    // The History entry of the run, the first items that failed ("name: why"), and what else the message should say.
    public string ReportId { get; init; } = string.Empty;
    public IReadOnlyList<string> FirstFailures { get; init; } = [];
    public IReadOnlyList<string> Notes { get; init; } = [];
}

// Partial class MainViewModel: saved jobs. Save the wizard's current setup as a job; load a job back into the wizard; or run one start to
// finish without a window (SharePointSmartCopy.exe --run-job). The run drives the same view model the wizard uses, so the copy, the report
// and the History entry are exactly what a run from the window would produce.
public partial class MainViewModel
{
    public bool CanSaveAsJob => (IsFilesScope && CopyJobs.Count > 0) || IsSiteScope || (IsLibraryScope && LibraryPreviewItems.Any());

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
            MatchSourcePermissions  = MatchSourcePermissions,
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
            Settings                = BuildSavedJobSettings(),
        };
        if (IsSiteScope)
        {
            if (SitePairs.Count > 1)
                foreach (var p in BuildRunSitePairs()) job.SitePairs.Add(new SavedJobPair { Source = p.SourceUrl, Target = p.TargetUrl, Content = p.Selection?.Libraries, ContentLists = p.Selection?.ListTitles?.ToList() });
            else
                job.SitePairs.Add(new SavedJobPair { Source = job.SourceUrl, Target = job.TargetUrl, Content = BuildRunSitePairs()[0].Selection?.Libraries, ContentLists = BuildRunSitePairs()[0].Selection?.ListTitles?.ToList() });
        }
        else if (IsLibraryScope)
            job.Libraries = LibraryPreviewItems.Select(SaveLibrary).ToList();
        else
            job.Roots = BuildSavedRoots();
        return job;
    }

    private SavedJobLibrary SaveLibrary(SharePointNode n)
    {
        var saved = new SavedJobLibrary
        {
            Title      = n.Name,
            DriveId    = n.IsCustomList ? string.Empty : n.DriveId,
            ListId     = n.IsCustomList ? n.Id : string.Empty,
            TargetName = string.IsNullOrWhiteSpace(n.OverrideName) ? null : n.OverrideName.Trim(),
        };
        if (!IsItemLevelList(n)) return saved;
        var loaded = n.Children.Where(c => c.Type == NodeType.ListItem).ToList();
        var ticked = loaded.Where(c => c.IsChecked == true).Select(c => c.Id).ToList();
        saved.ItemsOnly         = true;
        saved.ItemIds           = ticked.Count > 0 && ticked.Count < loaded.Count ? ticked : null;   // all of them = the whole list, also later
        saved.DestinationListId = n.IsCreatingNewDestination ? null : n.DestinationList?.Id;
        saved.DestinationName   = n.EffectiveDestinationName;
        saved.ColumnMappings    = [.. ListMappingContexts.FirstOrDefault(c => c.SourceListId == n.Id)?.Mappings ?? []];
        return saved;
    }

    // Parts of a saved job that are no longer there: the run starts with a failed row for each and copies the rest.
    private readonly List<(string Name, string Why)> _missingJobParts = [];

    // Ticks the job's libraries and lists in the tree. Returns null when at least one can be copied, else why not.
    private async Task<string?> SelectSavedLibrariesAsync(SavedJob job)
    {
        if (job.Libraries.Count == 0) return Loc.T("Job_NothingSelected");
        if (_librariesLoad != null) await _librariesLoad;   // started by the connection; a second read would replace the nodes ticked here
        if (LibrariesLoadProblem != null) return LibrariesLoadProblem;
        static string Id(string id) => id.Trim('{', '}');
        var found = new List<(SavedJobLibrary Saved, SharePointNode Node)>();
        foreach (var saved in job.Libraries)
        {
            var node = SourceLibraries.FirstOrDefault(n => saved.ListId.Length > 0
                ? n.IsCustomList && Id(n.Id).Equals(Id(saved.ListId), StringComparison.OrdinalIgnoreCase)
                : !n.IsCustomList && n.DriveId.Equals(saved.DriveId, StringComparison.OrdinalIgnoreCase));
            if (node == null) { _missingJobParts.Add((saved.Title, Loc.T("Job_PartMissing"))); continue; }
            node.OverrideName = saved.TargetName;
            if (!saved.ItemsOnly) node.IsChecked = true;
            else if (saved.ItemIds == null) node.IsChecked = null;
            else
            {
                await LoadNodeChildrenAsync(node);
                var wanted = saved.ItemIds.ToHashSet();
                var here   = node.Children.Where(c => wanted.Contains(c.Id)).ToList();
                if (here.Count == 0) { _missingJobParts.Add((saved.Title, Loc.T("Job_PartMissing"))); continue; }
                foreach (var child in here) child.IsChecked = true;
            }
            found.Add((saved, node));
        }

        RebuildItemDestinations();
        foreach (var (saved, node) in found.Where(f => f.Saved.ItemsOnly).ToList())
        {
            var destination = TargetCustomLists.FirstOrDefault(l => saved.DestinationListId == null
                ? l.Id == SharePointNode.NewDestinationSentinelId
                : Id(l.Id).Equals(Id(saved.DestinationListId), StringComparison.OrdinalIgnoreCase));
            if (destination == null)
            {
                _missingJobParts.Add((saved.Title, Loc.T("Job_DestinationMissing", saved.DestinationName)));
                node.SetCheckedDeep(false);
                found.Remove((saved, node));
                continue;
            }
            node.DestinationList = destination;
            if (saved.DestinationListId == null) node.NewDestinationName = saved.DestinationName;
        }
        RebuildItemDestinations();
        NotifySelectionChanged();
        if (found.Count == 0) return string.Join(" ", _missingJobParts.Select(m => $"{m.Name}: {m.Why}"));

        if (IsItemSelectionActive)
        {
            _columnLoadTask = LoadTargetColumnsAsync();
            await _columnLoadTask;
            foreach (var (saved, node) in found.Where(f => f.Saved.ColumnMappings.Count > 0))
                if (ListMappingContexts.FirstOrDefault(c => c.SourceListId == node.Id) is { } context) { context.Mappings.Clear(); context.Mappings.AddRange(saved.ColumnMappings); }
            OnPropertyChanged(nameof(MappingButtonLabel));
        }
        return null;
    }

    // Called at the start of a library or site run.
    private void AddMissingJobParts()
    {
        foreach (var (name, why) in _missingJobParts)
            CopyResults.Add(new CopyResult { FileName = name, SourcePath = $"{SourceUrl.TrimEnd('/')}/{name}", TargetPath = TargetUrl.TrimEnd('/'), Status = CopyStatus.Failed, ErrorMessage = why, IsLibraryCreation = true });
        _missingJobParts.Clear();
    }

    public SavedJobSettings BuildSavedJobSettings()
    {
        static SavedJobRegistration? Of(AzureRegistration? r) => r == null ? null : new SavedJobRegistration { Name = r.Name, ClientId = r.ClientId, TenantId = r.TenantId };
        return new SavedJobSettings
        {
            ConnectionMode                = Settings.ConnectionMode,
            SourceRegistration            = Of(Settings.ActiveRegistration),
            TargetRegistration            = IsMultiTenant && Settings.TargetRegistrationIndex != null ? Of(Settings.TargetRegistration) : null,
            IdentityMapping               = EffectiveIdentityMapping,
            ColumnMappings                = [.. ColumnMappings],
            ReapplyFolderMetadataEveryRun = ReapplyFolderMetadataEveryRun,
            CopyLibraryContent            = CopyLibraryContent,
            RemapPageWebPartUrls          = RemapPageWebPartUrls,
            CopyNavigation                = CopyNavigation,
            CopyLookupDependencies        = CopyLookupDependencies,
            CopyTermSets                  = CopyTermSets,
            CopyViews                     = CopyViews,
            CopyListSettings              = CopyListSettings,
            CopyContentTypes              = CopyContentTypes,
            CopyColumnRules               = CopyColumnRules,
            CopyTemplates                 = CopyTemplates,
            UpdateExistingStructure       = UpdateExistingStructure,
            CopySiteDefinitions           = CopySiteDefinitions,
            CopySiteSettings              = CopySiteSettings,
        };
    }

    // The job's connection mode, registrations and people mapping. Returns null when they are in place, else why not.
    private string? ApplySavedJobConnection(SavedJobSettings? s)
    {
        UseIdentityMapping(s?.IdentityMapping);
        if (s == null) return null;
        var multi  = s.ConnectionMode == ConnectionMode.MultiTenant;
        var source = s.SourceRegistration == null ? Settings.ActiveRegistrationIndex : Settings.IndexOfRegistration(s.SourceRegistration);
        if (source < 0) return Loc.T("Job_RegistrationGone", s.SourceRegistration!.Name);
        int? target = multi && s.TargetRegistration != null ? Settings.IndexOfRegistration(s.TargetRegistration) : null;
        if (target < 0) return Loc.T("Job_RegistrationGone", s.TargetRegistration!.Name);

        if (Settings.ConnectionMode == s.ConnectionMode && Settings.ActiveRegistrationIndex == source && (!multi || Settings.TargetRegistrationIndex == target)) return null;
        Settings.ConnectionMode          = s.ConnectionMode;
        Settings.ActiveRegistrationIndex = source;
        if (multi) Settings.TargetRegistrationIndex = target;
        ApplyRegistrationChoice();
        OnPropertyChanged(nameof(IsMultiTenant));
        OnPropertyChanged(nameof(IsSingleTenant));
        OnPropertyChanged(nameof(HeaderAccountsText));
        return null;
    }

    private void ApplySavedJobOptions(SavedJob job)
    {
        if (job.Settings is { } s)
        {
            ReapplyFolderMetadataEveryRun = s.ReapplyFolderMetadataEveryRun;
            CopyLibraryContent      = s.CopyLibraryContent;
            RemapPageWebPartUrls    = s.RemapPageWebPartUrls;
            CopyNavigation          = s.CopyNavigation;
            CopyLookupDependencies  = s.CopyLookupDependencies;
            CopyTermSets            = s.CopyTermSets;
            CopyViews               = s.CopyViews;
            CopyListSettings        = s.CopyListSettings;
            CopyContentTypes        = s.CopyContentTypes;
            CopyColumnRules         = s.CopyColumnRules;
            CopyTemplates           = s.CopyTemplates;
            UpdateExistingStructure = s.UpdateExistingStructure;
            CopySiteDefinitions     = s.CopySiteDefinitions;
            CopySiteSettings        = s.CopySiteSettings;
        }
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
        MatchSourcePermissions = job.MatchSourcePermissions;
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
        _missingJobParts.Clear();
        CopyScope = job.Scope;
        if (ApplySavedJobConnection(job.Settings) is { } connectionProblem) return connectionProblem;
        ApplySavedJobOptions(job);
        foreach (var mapping in job.Settings?.ColumnMappings ?? []) ColumnMappings.Add(mapping);
        OnPropertyChanged(nameof(MappingButtonLabel));

        var firstPair = job.SitePairs.FirstOrDefault();
        SourceUrl = job.Scope == CopyScope.Site && firstPair != null ? firstPair.Source : job.SourceUrl;
        TargetUrl = job.Scope == CopyScope.Site && firstPair != null ? firstPair.Target : job.TargetUrl;

        _restoredSelections.Clear();
        foreach (var pair in job.SitePairs.Where(p => p.Content != null))
            _restoredSelections[pair.Source.TrimEnd('/')] = new ContentSelection { Libraries = new Dictionary<string, List<string>?>(pair.Content!, StringComparer.OrdinalIgnoreCase), ListTitles = pair.ContentLists == null ? null : new HashSet<string>(pair.ContentLists, StringComparer.OrdinalIgnoreCase) };

        await ConnectSourceCommand.ExecuteAsync(null);
        if (!SourceConnected) return Loc.T("Job_CouldNotConnect", SourceUrl, SourceStatus);
        await ConnectTargetCommand.ExecuteAsync(null);
        if (!TargetConnected) return Loc.T("Job_CouldNotConnect", TargetUrl, TargetStatus);

        if (job.Scope == CopyScope.Files)
        {
            if (job.Roots.Count == 0) return Loc.T("Job_NothingSelected");
            var (roots, pathProblem) = await ResolveJobPathsAsync(job.Roots);
            if (pathProblem != null) return pathProblem;
            var copies = await BuildJobsFromRootsAsync(roots);
            if (await CopyIntoItselfProblemAsync(copies) is { } intoItself) return intoItself;
            foreach (var j in copies) CopyJobs.Add(j);
        }
        else if (job.Scope == CopyScope.Library)
        {
            if (await SelectSavedLibrariesAsync(job) is { } libraryProblem) return libraryProblem;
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

    // The roots of an imported job name paths: find the drive and item ids. The job itself is not changed, so its file keeps the paths.
    private async Task<(List<SavedReportRoot> Roots, string? Problem)> ResolveJobPathsAsync(List<SavedReportRoot> roots)
    {
        if (roots.All(r => r.SourcePath == null)) return (roots, null);
        var sourceSite = SourceUrl.TrimEnd('/');
        var sourceLibraries = await SpService.GetLibrariesAsync(await SpService.GetSiteIdAsync(sourceSite), sourceSite);
        var targetLibraries = await SpService.GetLibrariesAsync(TargetSiteId, TargetUrl.TrimEnd('/'));

        var resolved = new List<SavedReportRoot>();
        var problems = new List<string>();   // all of them, so a job with several wrong paths is corrected once
        void Problem(string key, string path) => problems.Add(Loc.T(key, path));
        foreach (var root in roots)
        {
            if (root.SourcePath == null) { resolved.Add(root); continue; }
            var (source, sourceRest) = FindLibrary(sourceLibraries, root.SourcePath);
            if (source == null) Problem("Job_PathNotFound", $"{sourceSite}/{root.SourcePath}");
            var (target, targetRest) = FindLibrary(targetLibraries, root.TargetPath ?? string.Empty);
            if (target == null) Problem("Job_PathNotFound", $"{TargetUrl.TrimEnd('/')}/{root.TargetPath}");
            if (source == null) continue;

            // a page copied as a file arrives empty; the Pages scope copies its content
            if (source.ServerRelativePath?.EndsWith("/SitePages", StringComparison.OrdinalIgnoreCase) == true)
            {
                Problem("Job_PathIsPage", $"{sourceSite}/{root.SourcePath}");
                continue;
            }

            var found = new SavedReportRoot
            {
                SourceDriveId = source.DriveId, SourceItemId = "root", SourceName = source.Name, IsFolder = true, IsLibrary = true,
                TargetDriveId = target?.DriveId ?? string.Empty, TargetParentItemId = "root", TargetSubFolderPath = targetRest,
            };
            if (sourceRest.Length > 0)
            {
                var id = await SpService.ResolveItemIdByPathAsync(source.DriveId, "root", sourceRest);
                if (id == null) { Problem("Job_PathNotFound", $"{sourceSite}/{root.SourcePath}"); continue; }
                var (name, isFolder) = await SpService.GetItemNameAsync(source.DriveId, id);
                (found.SourceItemId, found.SourceName, found.IsFolder, found.IsLibrary) = (id, name, isFolder, false);
            }
            resolved.Add(found);
        }
        return (resolved, problems.Count > 0 ? string.Join("\n", problems.Distinct()) : null);

        // "Shared Documents/HR": the library by its address ("Shared Documents") or else its title ("Documents"), and what is left of the path.
        static (SharePointNode? Library, string Remainder) FindLibrary(List<SharePointNode> libraries, string path)
        {
            var parts = path.Replace('\\', '/').Split('/', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) return (null, string.Empty);
            var library = libraries.FirstOrDefault(l => l.ServerRelativePath?.Split('/')[^1].Equals(parts[0], StringComparison.OrdinalIgnoreCase) == true)
                          ?? libraries.FirstOrDefault(l => l.Name.Equals(parts[0], StringComparison.OrdinalIgnoreCase));
            return (library, string.Join('/', parts[1..]));
        }
    }

    // never quietly run with other choices than the ones that were saved, nor without a filter or time window that cannot be read
    private string? OptionsProblem(SavedJob job)
    {
        if (AdminPolicy.Current.Problem(job.OverwriteMode == Models.OverwriteMode.Overwrite, job.CopyPermissions) is { } blocked) return blocked;
        var filtered = job.Scope == CopyScope.Files || (job.Scope is CopyScope.Library or CopyScope.Site && (job.Settings?.CopyLibraryContent ?? CopyLibraryContent));
        if (filtered && FilterProblemOf(job.FilterModifiedAfter, job.FilterModifiedBefore, job.FilterMinSizeMb, job.FilterMaxSizeMb) is { Length: > 0 } badFilter) return badFilter;
        return RunControlsProblemOf(job.SpeedLimitMb, job.WindowFrom, job.WindowTo) is { Length: > 0 } badControl ? badControl : null;
    }

    // Connects both sides of a saved job and looks up everything it names, without copying. Returns what is wrong; empty = it can run.
    public async Task<IReadOnlyList<string>> CheckSavedJobAsync(SavedJob job)
    {
        var problems = new List<string>();
        try
        {
            if (OptionsProblem(job) is { } badOption) problems.Add(badOption);
            string? thrown = null;
            try
            {
                if (await ApplySavedJobAsync(job) is { } problem) problems.AddRange(problem.Split('\n'));
                else problems.AddRange(_missingJobParts.Select(m => $"{m.Name}: {m.Why}"));
            }
            catch (Exception ex) { thrown = ex.Message; }   // often a library that is gone: the roots below then name it
            problems.AddRange(SitePairs.Where(p => p.TargetProblem.Length > 0).Select(p => $"{p.Label}: {p.TargetProblem}"));
            var before = problems.Count;
            if (job.Scope == CopyScope.Files && TargetConnected)
                foreach (var root in job.Roots.Where(r => r.SourcePath == null))
                {
                    if (IsMultiTenant)
                    {
                        Router.RegisterDrive(root.SourceDriveId, AuthService);
                        Router.RegisterDrive(root.TargetDriveId, TargetAuthService);
                    }
                    await LookUpAsync(root.SourceDriveId, root.SourceItemId, "Job_CheckSourceGone", root.SourceName);
                    await LookUpAsync(root.TargetDriveId, root.TargetParentItemId, "Job_CheckTargetGone", root.SourceName);
                }
            if (thrown != null && problems.Count == before) problems.Add(thrown);
        }
        catch (Exception ex) { problems.Add(ex.Message); }
        return problems;

        async Task LookUpAsync(string driveId, string itemId, string text, string name)
        {
            try { await SpService.GetItemNameAsync(driveId, itemId.Length == 0 ? "root" : itemId); }
            catch (Exception ex) { problems.Add(Loc.T(text, name, ex.Message)); }
        }
    }

    // Runs a saved job from start to finish and waits until the copy and its metadata pass are done. No window is needed: the answers the
    // wizard would ask for (flagged names, missing user mapping) take their unattended defaults, i.e. flagged items are left out and the run goes on.
    public async Task<SavedJobRunSummary> RunSavedJobAsync(SavedJob job)
    {
        var started = DateTimeOffset.Now;
        SavedJobRunSummary Failed(string why) => new(false, why, 0, 0, 0, 0, DateTimeOffset.Now - started, job.SourceUrl, job.TargetUrl);
        try
        {
            if (OptionsProblem(job) is { } badOption) return Failed(badOption);
            if (await ApplySavedJobAsync(job) is { } problem) return Failed(problem);
            CurrentStep = 3;
            if (job.Scope is CopyScope.Site or CopyScope.Library) await StartLibraryCopyAsync(); else await StartCopyAsync();
            // the metadata pass (folder dates, people, permissions) outlives the copy call
            var deadline = DateTimeOffset.Now.AddHours(12);
            while ((IsCopying || IsUpdatingMetadata) && DateTimeOffset.Now < deadline) await Task.Delay(1000);
            await ReportHistoryService.Pending;
            var runProblem = RunError != null ? Loc.T("VM_VerdictRunError", RunError)
                : IsCopying || IsUpdatingMetadata || IsMetadataCancelled ? Loc.T("Job_MetadataUnfinished") : null;
            return new SavedJobRunSummary(true, runProblem, SuccessCount, FailedCount, SkippedCount, CancelledCount, DateTimeOffset.Now - started, job.SourceUrl, job.TargetUrl)
            {
                ReportId      = _lastLinkReportRunId,
                FirstFailures = CopyResults.Where(r => r.Status == CopyStatus.Failed).Take(JobNotifier.MostFailures).Select(r => $"{r.FileName}: {r.ErrorMessage}").ToList(),
                Notes         = _sourceChangesText.Length > 0 ? [_sourceChangesText] : [],
            };
        }
        catch (Exception ex)
        {
            DiagnosticsLog.WriteCrash("Saved job run", ex);
            return Failed(ex.Message);
        }
    }

    // The certificates this window or run signs in with that expire soon.
    public List<CertificateCheck.Expiring> ExpiringCertificates() =>
        CertificateCheck.Soon(IsMultiTenant ? [Settings.ActiveRegistration, Settings.TargetRegistration] : [Settings.ActiveRegistration]);

    // Said on the first screen when the app starts.
    public void ShowCertificateWarnings()
    {
        var soon = ExpiringCertificates();
        if (soon.Count == 0) return;
        ConnectionNotice = string.Join("\n", soon.Select(s => s.Text));
        ConnectionNoticeNeedsSettings = true;
    }

    // A line for the job list and the report: "sites/Marketing → sites/Archive (selected items: 3)".
    public static string DescribeJob(SavedJob j) =>
        $"{SitePair.ShortUrl(j.SourceUrl)} → {SitePair.ShortUrl(j.TargetUrl)} (" + (j.Scope switch
        {
            CopyScope.Site    => Loc.T("VM_StartSummarySites", Math.Max(1, j.SitePairs.Count)),
            CopyScope.Library => Loc.T("VM_StartSummaryLibraries", j.Libraries.Count),
            _                 => Loc.T("VM_StartSummaryItems", j.Roots.Count, string.Empty),
        }) + ")";
}
