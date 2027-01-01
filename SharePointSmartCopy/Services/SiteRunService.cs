using System.Collections.ObjectModel;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SpColumnDef = SharePointSmartCopy.Models.ColumnDefinition;

namespace SharePointSmartCopy.Services;

// What a site/library run needs from whoever hosts it: the options the user picked, the results list, and the few things that
// report back to a screen. The main window's view model is the host in the app; the live test harness supplies its own.
public interface ISiteRunHost
{
    // options
    bool IsSiteScope { get; }
    bool CopyPermissions { get; }
    bool CopyLibraryContent { get; }
    bool CopyVersions { get; }
    bool CopyAllVersions { get; }
    int MaxVersions { get; }
    int ListItemVersionLimit { get; }
    CopyMode CopyMode { get; }
    OverwriteMode OverwriteMode { get; }
    int MaxParallelCopies { get; }
    bool EffectiveCopyCustomColumns { get; }
    bool CopyCustomColumns { get; }
    bool CopySiteDefinitions { get; }
    bool CopyLookupDependencies { get; }
    bool RemapPageWebPartUrls { get; }
    bool PreserveMetadata { get; }
    bool AutoFixNames { get; }
    bool CopySiteGroupMembers { get; }
    bool MatchSourcePermissions { get; }
    bool CopySiteAppearance { get; }
    CopyFilter? Filter { get; }
    bool ReapplyFolderMetadataEveryRun { get; }
    bool UpdateExistingStructure { get; }
    ObservableCollection<ColumnMapping> ColumnMappings { get; }
    IReadOnlyList<ListMappingContext> ListMappingContexts { get; }
    // Library scope: the libraries and lists ticked in the source tree (unused in Site scope).
    IEnumerable<SharePointNode> SourceLibraries { get; }

    // results and progress
    ObservableCollection<CopyResult> CopyResults { get; }
    string StatusMessage { set; }
    void PushActivity(string message);
    IProgress<bool>? MakeMetadataProgress();
    void AddPermissionResult(PermissionCopyResult perm, string targetPath, CopyResult? targetRow = null);
    void AddColumnCreationResult(string listTitle, string targetPath, (List<string> Created, List<string> Failed) result);
    void ReportBulkReadFailure(string siteUrl, Exception ex);

    // the pair loop's bookkeeping (which site is being copied, how it ended)
    void BeginPair(SitePair pair, int index, int count);
    void PairDone(SitePair pair);
    void PairCanceled(SitePair pair);
    void PairFailed(SitePair pair, Exception ex);
}

// Copies the sites (or libraries) of one run: for each source/target pair its structure, lists, libraries, items, files and pages.
// One site failing does not stop the others. Moved out of the main window's view model so a run can be driven and tested without a window.
public sealed class SiteRunService(
    ISiteRunHost host,
    SharePointService spService,
    LibraryCopyService libraryCopyService,
    CopyService copyService,
    PermissionCopyService permissionCopyService,
    CancellationTokenSource copyCts)
{
    private readonly ISiteRunHost _host = host;
    private SharePointService SpService => spService;
    private readonly LibraryCopyService _libraryCopyService = libraryCopyService;
    private readonly CopyService _copyService = copyService;
    private PermissionCopyService _permissionCopyService = permissionCopyService;
    private readonly CancellationTokenSource _copyCts = copyCts;

    private SitePair _pair = new();
    private bool _multiSite;
    private Dictionary<string, Dictionary<string, object?>> _bulkFieldCache = [];
    private Dictionary<string, FileMetadata> _sourceMetaCache = [];

    // the pair being copied
    private string SourceUrl => _pair.SourceUrl;
    private string TargetUrl => _pair.TargetUrl;
    private string SourceSiteId => _pair.SourceSiteId;
    private string TargetSiteId => _pair.TargetSiteId;

    // the host's options and outputs
    private bool IsSiteScope => _host.IsSiteScope;
    private bool CopyPermissions => _host.CopyPermissions;
    private bool CopyLibraryContent => _host.CopyLibraryContent;
    private bool CopyVersions => _host.CopyVersions;
    private bool CopyAllVersions => _host.CopyAllVersions;
    private int MaxVersions => _host.MaxVersions;
    private int ListItemVersionLimit => _host.ListItemVersionLimit;
    private CopyMode CopyMode => _host.CopyMode;
    private OverwriteMode OverwriteMode => _host.OverwriteMode;
    private int MaxParallelCopies => _host.MaxParallelCopies;
    private bool EffectiveCopyCustomColumns => _host.EffectiveCopyCustomColumns;
    private bool CopyCustomColumns => _host.CopyCustomColumns;
    private bool CopySiteDefinitions => _host.CopySiteDefinitions;
    private bool CopyLookupDependencies => _host.CopyLookupDependencies;
    private bool RemapPageWebPartUrls => _host.RemapPageWebPartUrls;
    private bool PreserveMetadata => _host.PreserveMetadata;
    private bool AutoFixNames => _host.AutoFixNames;
    private bool CopySiteGroupMembers => _host.CopySiteGroupMembers;
    private bool CopySiteAppearance => _host.CopySiteAppearance;
    private CopyFilter? Filter => _host.Filter;
    private bool ReapplyFolderMetadataEveryRun => _host.ReapplyFolderMetadataEveryRun;
    private bool UpdateExistingStructure => _host.UpdateExistingStructure;
    private ObservableCollection<ColumnMapping> ColumnMappings => _host.ColumnMappings;
    private IReadOnlyList<ListMappingContext> ListMappingContexts => _host.ListMappingContexts;
    private IEnumerable<SharePointNode> SourceLibraries => _host.SourceLibraries;
    private ObservableCollection<CopyResult> CopyResults => _host.CopyResults;
    private string StatusMessage { set => _host.StatusMessage = value; }
    private void PushActivity(string message) => _host.PushActivity(message);
    private IProgress<bool>? MakeMetadataProgress() => _host.MakeMetadataProgress();
    private void AddPermissionResult(PermissionCopyResult perm, string targetPath, CopyResult? targetRow = null) => _host.AddPermissionResult(perm, targetPath, targetRow);
    private void AddColumnCreationResult(string listTitle, string targetPath, (List<string> Created, List<string> Failed) result) => _host.AddColumnCreationResult(listTitle, targetPath, result);
    private void ReportBulkReadFailure(string siteUrl, Exception ex) => _host.ReportBulkReadFailure(siteUrl, ex);

    // Copies every pair in turn. A pair that fails is recorded and the next one still runs (only in a multi-site run: a single
    // site's failure is the run's failure). Cancellation stops the whole run.
    public async Task RunPairsAsync(IReadOnlyList<SitePair> pairs, bool multiSite)
    {
        _multiSite = multiSite;
        for (var i = 0; i < pairs.Count; i++)
        {
            var pair = pairs[i];
            _copyCts.Token.ThrowIfCancellationRequested();
            if (multiSite) _host.BeginPair(pair, i, pairs.Count);
            try
            {
                await CopyPairAsync(pair);
                // The file copy turns a cancel into Cancelled rows and returns normally; the run must still stop here, and this site
                // must not be reported as done.
                _copyCts.Token.ThrowIfCancellationRequested();
                if (multiSite) _host.PairDone(pair);
            }
            catch (OperationCanceledException)
            {
                if (multiSite) _host.PairCanceled(pair);
                throw;
            }
            catch (Exception ex) when (multiSite)
            {
                // One site failing must not stop the others: record it and carry on.
                _host.PairFailed(pair, ex);
                var failed = new CopyResult
                {
                    FileName = pair.Label, SourcePath = pair.SourceUrl, TargetPath = pair.TargetUrl, SiteLabel = pair.Label,
                    Status = CopyStatus.Failed, ErrorMessage = ex.Message, IsLibraryCreation = true,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(failed));
            }
        }
        // Links from one copied site to another are rewritten to point at the copy (SharePointService.SiteUrlMap); said once, with the results.
        if (multiSite && !_copyCts.IsCancellationRequested)
        {
            var note = new CopyResult
            {
                FileName = Loc.T("VM_CrossSiteLinksTitle"), SourcePath = string.Empty, TargetPath = Loc.T("VM_AllSites"),
                Status = CopyStatus.Success, ErrorMessage = Loc.T("VM_CrossSiteLinksNote"), IsLibraryCreation = true,
                SiteLabel = Loc.T("VM_AllSites"),
            };
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(note));
        }
    }

    // A part of the site (its lists, a library's settings...) that could not be copied: a failed row, so the run does not end looking complete.
    private void AddFailedPart(string name, string targetPath, string message) =>
        System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(new CopyResult
        {
            FileName = name, SourcePath = SourceUrl.TrimEnd('/'), TargetPath = targetPath,
            Status = CopyStatus.Failed, ErrorMessage = message, IsLibraryCreation = true,
        }));
    // The permissions of a library or list itself. Not fatal: a problem is a row of its own.
    private async Task CopyListPermissionsAsync(string? sourceListId, Func<Task<string>> targetListId, string title)
    {
        var target = $"{TargetUrl.TrimEnd('/')}/{title}";
        try
        {
            var targetId = await targetListId();
            var hasUnique = await SpService.TryGetHasUniqueRoleAssignmentsAsync(
                SourceUrl.TrimEnd('/'), $"web/lists('{sourceListId}')", _copyCts.Token);
            var perm = await _permissionCopyService.CopyObjectPermissionsAsync(
                SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'),
                $"web/lists('{sourceListId}')", $"web/lists('{targetId}')", hasUnique, title, _copyCts.Token);
            if (perm.HasActivity) AddPermissionResult(perm, target);
        }
        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedPermissions(title, target, ex); }
    }

    private void AddFailedPermissions(string name, string targetPath, Exception ex) =>
        AddPermissionResult(new PermissionCopyResult(name, 0, [], Loc.T("Svc_PermException", ex.Message)), targetPath);
    private void AddFailedColumns(string listTitle, Exception ex) =>
        AddColumnCreationResult(listTitle, $"{TargetUrl.TrimEnd('/')}/{listTitle}", ([], [ex.Message]));
    private void AddFailedStructure(string listTitle, Exception ex) =>
        AddFailedPart(Loc.T("VM_StructureFailedTitle", listTitle), $"{TargetUrl.TrimEnd('/')}/{listTitle}", ex.Message);

    // One source/target pair, start to finish.
    private async Task CopyPairAsync(SitePair pair)
    {
        _pair = pair;
        // "Fix links": everything under a site copied as a whole keeps its path, so links into it map by the site.
        if (LinkFixing.Enabled) LinkFixing.Map.AddSite(SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'));
            // A new instance per pair: the previous pair's folder-metadata pass is still running in the background, holding its own copy of
            // the target's role definitions and its user/group id caches. Re-initializing a shared instance would swap those underneath it,
            // so it could grant ids that belong to people on the other site.
            if (_multiSite) { _permissionCopyService = new PermissionCopyService(SpService) { MatchSource = _host.MatchSourcePermissions }; _permissionCopyService.GroupCreated += PushActivity; }
            // Pre-warm permission cache once before any copy loops.
            // For Site scope, also copy the web-level permissions.
            if (CopyPermissions)
            {
                // Site scope, opt-in: custom permission levels first (the role assignments below name them), group members and site
                // administrators after the groups exist.
                SitePermissionSetupService? setup = null;
                var levelsCreated = 0;
                var levelFailures = new List<string>();
                if (IsSiteScope && CopySiteGroupMembers)
                {
                    setup = new SitePermissionSetupService(SpService);
                    try { (levelsCreated, levelFailures) = await setup.CopyPermissionLevelsAsync(SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'), _copyCts.Token); }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { levelFailures = [ex.Message]; }
                }
                try { await _permissionCopyService.InitializeAsync(TargetUrl.TrimEnd('/'), _copyCts.Token); }
                // not fatal: every object that needs the permission levels then says why its permissions were not copied
                catch (Exception ex) when (!_copyCts.IsCancellationRequested) { PushActivity(Loc.T("Svc_PermException", ex.Message)); }

                if (IsSiteScope)
                {
                    try
                    {
                        var perm = await _permissionCopyService.CopyObjectPermissionsAsync(
                            SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'),
                            "web", "web",
                            hasUniquePermissions: true,
                            "Site", _copyCts.Token);
                        if (perm.HasActivity)
                            AddPermissionResult(perm, TargetUrl.TrimEnd('/'));
                    }
                    catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedPermissions("Site", TargetUrl.TrimEnd('/'), ex); }
                    if (setup != null)
                    {
                        try
                        {
                            var outcome = await setup.CopyGroupMembersAndAdminsAsync(SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'), levelsCreated, levelFailures, _copyCts.Token);
                            AddPermissionResult(new PermissionCopyResult(Loc.T("Perm_SetupName"), outcome.Applied, outcome.Left,
                                outcome.Failed.Count > 0 ? string.Join("; ", outcome.Failed.Take(5)) : null, outcome.Failed), TargetUrl.TrimEnd('/'));
                            PushActivity(Loc.T("Perm_SetupDone", outcome.LevelsCreated, outcome.MembersAdded, outcome.AdminsAdded, outcome.Left.Count));
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex)
                        {
                            PushActivity(Loc.T("Perm_SetupFailed", ex.Message));
                            AddFailedPart(Loc.T("Perm_SetupName"), TargetUrl.TrimEnd('/'), Loc.T("Perm_SetupFailed", ex.Message));
                        }
                    }
                }
            }

            // Site scope: the site-wide definitions first (custom site columns and content types, navigation, site settings),
            // so the lists created below can use them.
            if (IsSiteScope)
            {
                var siteResult = new CopyResult
                {
                    FileName   = Loc.T("VM_SiteStructure"),
                    SourcePath = SourceUrl.TrimEnd('/'),
                    TargetPath = TargetUrl.TrimEnd('/'),
                    Status     = CopyStatus.Copying,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(siteResult));
                try
                {
                    StatusMessage = Loc.T("VM_CopyingSiteStructure");
                    var siteNotes = await _libraryCopyService.CopySiteStructureAsync(
                        SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'), _copyCts.Token);
                    siteResult.Status       = CopyStatus.Success;
                    siteResult.ErrorMessage = siteNotes.Count > 0 ? string.Join("; ", siteNotes.Take(5)) : null;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    siteResult.Status       = CopyStatus.Failed;
                    siteResult.ErrorMessage = ex.Message;
                }
            }

            if (IsSiteScope && CopySiteAppearance)
            {
                var lookResult = new CopyResult
                {
                    FileName   = Loc.T("Look_Name"),
                    SourcePath = SourceUrl.TrimEnd('/'),
                    TargetPath = TargetUrl.TrimEnd('/'),
                    Status     = CopyStatus.Copying,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(lookResult));
                try
                {
                    var look = await new SiteAppearanceService(SpService).CopyAsync(SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'), _copyCts.Token);
                    var notes = look.Failed.Concat(look.Left).ToList();
                    lookResult.Status       = look.Failed.Count > 0 && look.Applied == 0 ? CopyStatus.Failed : CopyStatus.Success;
                    lookResult.ErrorMessage = notes.Count > 0 ? string.Join("; ", notes.Take(5)) : null;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { lookResult.Status = CopyStatus.Failed; lookResult.ErrorMessage = ex.Message; }
            }

            List<LibraryDefinition> definitions;
            var listDefinitions = new List<(LibraryDefinition Def, int BaseTemplate, SharePointNode? SourceNode)>();
            if (IsSiteScope)
            {
                StatusMessage = Loc.T("VM_ReadingSiteStructure");
                (definitions, var unreadable) = await _libraryCopyService.ReadAllLibraryDefinitionsAsync(
                    SourceSiteId, SourceUrl.TrimEnd('/'));
                foreach (var (title, error) in unreadable.Where(u => _pair.Selection is not { } picked || picked.Includes(u.Title)))
                    AddFailedPart(title, $"{TargetUrl.TrimEnd('/')}/{title}", Loc.T("VM_LibraryNotRead", error));
                // "Choose what to copy": only the chosen libraries (a library that is not chosen is left out with its structure).
                if (_pair.Selection is { } chosen)
                {
                    definitions = [.. definitions.Where(d => chosen.Includes(d.Title))];
                    PushActivity(Loc.T("Sel_Active", definitions.Count, chosen.ChoiceCount));
                }
            }
            else
            {
                StatusMessage = Loc.T("VM_ReadingLibraryStructure");
                definitions   = [];
                foreach (var lib in SourceLibraries)
                {
                    foreach (var node in lib.GetCheckedNodes().Where(n => n.Type == NodeType.Library))
                    {
                        if (node.IsCustomList)
                        {
                            var def = await _libraryCopyService.ReadListDefinitionAsync(
                                SourceUrl.TrimEnd('/'), node.Id, node.Name);
                            if (!string.IsNullOrWhiteSpace(node.OverrideName))
                                def.Title = node.OverrideName.Trim();
                            listDefinitions.Add((def, node.ListBaseTemplate, node));
                        }
                        else
                        {
                            var def = await _libraryCopyService.ReadLibraryDefinitionAsync(
                                SourceUrl.TrimEnd('/'), node.DriveId);
                            if (!string.IsNullOrWhiteSpace(node.OverrideName))
                                def.Title = node.OverrideName.Trim();
                            definitions.Add(def);
                        }
                    }

                    // Items-only mode (IsChecked == null) or partial item selection (IsChecked == false with
                    // individual children checked): list node itself is not fully checked.
                    if (lib.Type == NodeType.Library && lib.IsCustomList && lib.IsChecked != true)
                    {
                        var isItemsOnly   = lib.IsChecked == null;
                        var hasSelected   = isItemsOnly || lib.Children.Any(c => c.Type == NodeType.ListItem && c.IsChecked == true);
                        if (hasSelected)
                        {
                            var def = await _libraryCopyService.ReadListDefinitionAsync(
                                SourceUrl.TrimEnd('/'), lib.Id, lib.Name);
                            if (!string.IsNullOrWhiteSpace(lib.OverrideName))
                                def.Title = lib.OverrideName.Trim();
                            listDefinitions.Add((def, lib.ListBaseTemplate, lib));
                        }
                    }
                }
            }

            // Library scope: lists that the selected lists look up are copied too (so lookup columns can
            // bind and values resolve), repeating until no new dependency appears. They get a synthetic
            // checked node so they are copied as whole lists, not as items-only.
            if (!IsSiteScope && CopyLookupDependencies && EffectiveCopyCustomColumns)
            {
                try
                {
                    static string Norm(string? id) => (id ?? string.Empty).Trim('{', '}').ToLowerInvariant();
                    var customLists = (await SpService.GetCustomListsAsync(SourceUrl.TrimEnd('/')))
                        .ToDictionary(l => Norm(l.Item1), l => l, StringComparer.OrdinalIgnoreCase);
                    var have = new HashSet<string>(
                        listDefinitions.Select(l => Norm(l.Def.SourceListId))
                            .Concat(definitions.Select(d => Norm(d.SourceListId))),
                        StringComparer.OrdinalIgnoreCase);
                    for (var pass = 0; pass < 10; pass++)
                    {
                        var wanted = listDefinitions.Select(l => l.Def).Concat(definitions)
                            .SelectMany(d => d.Columns)
                            .Where(c => SpColumnDef.IsLookupType(c.FieldType) && !string.IsNullOrEmpty(c.LookupListId))
                            .Select(c => Norm(c.LookupListId))
                            .Where(id => !have.Contains(id) && customLists.ContainsKey(id))
                            .Distinct().ToList();
                        if (wanted.Count == 0) break;
                        foreach (var id in wanted)
                        {
                            have.Add(id);
                            var (listId, listTitle, listBase) = customLists[id];
                            var dep = await _libraryCopyService.ReadListDefinitionAsync(
                                SourceUrl.TrimEnd('/'), listId, listTitle);
                            var node = new SharePointNode
                            {
                                Name = listTitle, Id = listId, Type = NodeType.Library,
                                IsCustomList = true, ListBaseTemplate = listBase,
                                SiteId = SourceSiteId, SiteUrl = SourceUrl.TrimEnd('/'),
                                IsChecked = true,
                            };
                            listDefinitions.Add((dep, listBase, node));
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    AddFailedPart(Loc.T("VM_ListsRowTitle"), TargetUrl.TrimEnd('/'), Loc.T("VM_LookupListsNotRead", ex.Message));
                }
            }

            StatusMessage = string.Empty;

            // Site scope, in dependency order so a Lookup column can bind and its values resolve:
            //   1. structure: create EVERY library and custom list (no content yet)
            //   2. fix-up: re-add columns that couldn't be created in step 1 (a Lookup column needs
            //      its target list to exist, and lists are created in source order)
            //   3. custom-list items, ordered so a list is copied after the lists it looks up
            //   4. library files (below) — their lookup values resolve against the copied items
            // Values are matched by display text against the target list's items, so the referenced
            // items must already be there when each value is written.
            var preLibs           = new Dictionary<string, (string newDriveId, string newServerRelativeUrl)>(StringComparer.OrdinalIgnoreCase);
            var preLists          = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var preColumnFailures = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            var siteLists         = new List<SiteListInfo>();
            if (IsSiteScope)
            {
                _copyCts.Token.ThrowIfCancellationRequested();
                try
                {
                    StatusMessage = Loc.T("VM_ReadingCustomLists");
                    List<(string Id, string Title, int BaseTemplate)> sourceLists = [];
                    try { sourceLists = await SpService.GetCustomListsAsync(SourceUrl.TrimEnd('/')); }
                    catch (Exception ex) when (!_copyCts.IsCancellationRequested)
                    {
                        // the libraries are still copied; the lists are reported as missing
                        AddFailedPart(Loc.T("VM_ListsRowTitle"), TargetUrl.TrimEnd('/'), Loc.T("VM_ListsNotRead", ex.Message));
                    }
                    foreach (var (srcListId, listTitle, baseTemplate) in sourceLists)
                    {
                        _copyCts.Token.ThrowIfCancellationRequested();
                        if (_pair.Selection is { } chosenLists && !chosenLists.IncludesList(listTitle)) continue;   // "Choose what to copy": a list that is not chosen
                        try
                        {
                            var def = await _libraryCopyService.ReadListDefinitionAsync(
                                SourceUrl.TrimEnd('/'), srcListId, listTitle);
                            siteLists.Add(new SiteListInfo(srcListId, listTitle, baseTemplate, def, null));
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex) { siteLists.Add(new SiteListInfo(srcListId, listTitle, baseTemplate, null, ex.Message)); }
                    }
                    siteLists = OrderByLookupDependency(siteLists, l => l.Def);

                    StatusMessage = Loc.T("VM_CreatingTargetColumns");
                    foreach (var def in definitions)
                    {
                        _copyCts.Token.ThrowIfCancellationRequested();
                        try
                        {
                            preLibs[def.Title] = await _libraryCopyService.CreateLibraryAsync(
                                TargetUrl.TrimEnd('/'), TargetSiteId, def, ColumnMappings);
                            preColumnFailures[def.Title] = [.. _libraryCopyService.LastColumnCreationFailures];
                        }
                        catch (OperationCanceledException) { throw; }
                        catch { /* the library's own pass below retries and reports (incl. already-exists) */ }
                    }
                    foreach (var sl in siteLists.Where(l => l.Def != null))
                    {
                        _copyCts.Token.ThrowIfCancellationRequested();
                        try
                        {
                            preLists[sl.Title] = await _libraryCopyService.CreateCustomListAsync(
                                TargetUrl.TrimEnd('/'), TargetSiteId, sl.Def!, sl.BaseTemplate);
                            preColumnFailures[sl.Title] = [.. _libraryCopyService.LastColumnCreationFailures];
                        }
                        catch (OperationCanceledException) { throw; }
                        catch { /* the list's own pass below retries and reports (incl. already-exists) */ }
                    }

                    // Fix-up: any column still missing (typically a Lookup whose list didn't exist yet).
                    // AddMissingColumnsAsync skips columns that exist, so this is a no-op otherwise.
                    var shellDefs = definitions.Where(d => preLibs.ContainsKey(d.Title))
                        .Select(d => (d.Title, Def: d, ListId: (string?)null, RelUrl: (string?)preLibs[d.Title].newServerRelativeUrl))
                        .Concat(siteLists.Where(l => l.Def != null && preLists.ContainsKey(l.Title))
                            .Select(l => (l.Title, Def: l.Def!, ListId: (string?)preLists[l.Title], RelUrl: (string?)null)));
                    foreach (var (title, d, knownListId, relUrl) in shellDefs.ToList())
                    {
                        if (!preColumnFailures.TryGetValue(title, out var failed) || failed.Count == 0) continue;
                        _copyCts.Token.ThrowIfCancellationRequested();
                        try
                        {
                            var listId = knownListId
                                ?? await SpService.GetListIdByServerRelativeUrlAsync(TargetUrl.TrimEnd('/'), relUrl!);
                            var fix = await _libraryCopyService.AddMissingColumnsAsync(
                                TargetUrl.TrimEnd('/'), listId, d.Columns, d.SourceSiteUrl);
                            preColumnFailures[title] = fix.Failed;
                        }
                        catch (OperationCanceledException) { throw; }
                        catch { /* keep the original failure list */ }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { AddFailedPart(Loc.T("VM_ListsRowTitle"), TargetUrl.TrimEnd('/'), Loc.T("VM_ListCopyWarning", ex.Message)); }
                StatusMessage = string.Empty;

                await CopySiteCustomListsAsync(siteLists, preLists, preColumnFailures);
            }

            foreach (var def in definitions)
            {
                _copyCts.Token.ThrowIfCancellationRequested();

                // Emit a "library created" result row
                var libResult = new CopyResult
                {
                    FileName          = def.Title,
                    SourcePath        = $"{SourceUrl.TrimEnd('/')}/{def.Title}",
                    TargetPath        = $"{TargetUrl.TrimEnd('/')}/{def.Title}",
                    Status            = CopyStatus.Copying,
                    IsLibraryCreation = true,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(libResult));

                try
                {
                    // Site scope already created every library/list shell up front (see the structure
                    // pass above) so lookup columns could bind to lists that exist.
                    var hasShell = preLibs.TryGetValue(def.Title, out var shell);
                    var (newDriveId, newServerRelUrl) = hasShell
                        ? shell
                        : await _libraryCopyService.CreateLibraryAsync(
                            TargetUrl.TrimEnd('/'), TargetSiteId, def, ColumnMappings);
                    libResult.Status = CopyStatus.Success;
                    var colFailures = hasShell ? preColumnFailures[def.Title] : _libraryCopyService.LastColumnCreationFailures;
                    if (colFailures.Count > 0)
                        libResult.ErrorMessage =
                            Loc.T("VM_ColumnsCouldNotBeCreated", colFailures.Count, string.Join("; ", colFailures.Take(3)));
                    AppendViewNotes(libResult, def.Title);

                    if (CopyPermissions)
                        await CopyListPermissionsAsync(def.SourceListId, () => SpService.GetListIdByServerRelativeUrlAsync(TargetUrl.TrimEnd('/'), newServerRelUrl), def.Title);

                    if (CopyLibraryContent)
                    {
                        StatusMessage = Loc.T("VM_CopyingFilesInto", def.Title);

                        // Build file jobs targeting the new library
                        var newLibRoot = await SpService.GetLibraryRootItemIdAsync(newDriveId);
                        if (newLibRoot == null)
                        {
                            libResult.Status       = CopyStatus.Failed;
                            libResult.ErrorMessage = Loc.T("VM_LibraryRootIdMissing");
                        }
                        else
                        {
                            var fileJobs = new List<CopyJob>
                            {
                                new CopyJob
                                {
                                    SourceDriveId                  = def.SourceDriveId,
                                    SourceItemId                   = "root",
                                    SourceName                     = def.Title,
                                    SourceSiteUrl                  = def.SourceSiteUrl,
                                    SourceDisplayPath              = $"{def.SourceSiteUrl}/{def.Title}",
                                    TargetDriveId                  = newDriveId,
                                    TargetParentItemId             = newLibRoot,
                                    TargetSiteId                   = TargetSiteId,
                                    TargetSiteUrl                  = TargetUrl.TrimEnd('/'),
                                    TargetDisplayPath              = $"{TargetUrl.TrimEnd('/')}/{def.Title}",
                                    TargetLibraryServerRelativeUrl = newServerRelUrl,
                                    IsFolder                       = true,
                                    IsLibrary                      = true,
                                    ColumnMappings                 = [.. ColumnMappings],
                                    IncludeOnlyPaths               = _pair.Selection?.PathsFor(def.Title),
                                }
                            };

                            // Build bulk field cache for this library; also permission flags if enabled
                            _bulkFieldCache = [];
                            _sourceMetaCache = [];
                            var libPermFlags = new Dictionary<string, bool>();
                            try
                            {
                                if (EffectiveCopyCustomColumns)
                                {
                                    var wantsSystemMeta = CopyMode == CopyMode.MigrationApi && PreserveMetadata;
                                    var systemMeta = wantsSystemMeta ? new Dictionary<string, FileMetadata>() : null;
                                    var raw = await SpService.BulkReadCustomFieldsAsync(
                                        def.SourceSiteUrl, def.SourceListId, def.Columns,
                                        systemMetadataOut: systemMeta, ct: _copyCts.Token);
                                    _bulkFieldCache = raw.ToDictionary(
                                        kvp => $"{def.SourceListId}:{kvp.Key}", kvp => kvp.Value);
                                    if (systemMeta != null)
                                        _sourceMetaCache = systemMeta.ToDictionary(
                                            kvp => $"{def.SourceListId}:{kvp.Key}", kvp => kvp.Value);
                                }
                                if (CopyPermissions)
                                    libPermFlags = await SpService.BulkReadPermissionFlagsAsync(
                                        def.SourceSiteUrl, def.SourceListId, _copyCts.Token);
                            }
                            catch (Exception ex) { ReportBulkReadFailure(def.SourceSiteUrl, ex); }

                            int versionLimit = CopyVersions && !CopyAllVersions ? MaxVersions : 0;
                            await _copyService.ExecuteAsync(
                                fileJobs, CopyResults,
                                new CopyRunOptions
                                {
                                    OverwriteMode         = OverwriteMode,
                                    CopyVersions          = CopyVersions,
                                    MaxParallel           = MaxParallelCopies,
                                    MaxVersions           = versionLimit,
                                    CopyMode              = CopyMode,
                                    OnMetadataDone        = MakeMetadataProgress(),
                                    CopyCustomColumns     = EffectiveCopyCustomColumns,
                                    ColumnMappings        = [.. ColumnMappings],
                                    BulkFieldCache        = _bulkFieldCache,
                                    PreserveMetadata      = PreserveMetadata,
                                    ReapplyFolderMetadata = ReapplyFolderMetadataEveryRun,
                                    AutoFixNames          = AutoFixNames,
                                    Filter                = Filter,
                                    CopyPermissions       = CopyPermissions,
                                    PermissionService     = CopyPermissions ? _permissionCopyService : null,
                                    PermissionFlags       = libPermFlags,
                                    SourceMetaCache       = _sourceMetaCache,
                                },
                                _copyCts.Token);
                        }
                        StatusMessage = string.Empty;
                    }
                }
                catch (LibraryAlreadyExistsException alreadyEx)
                {
                    // Stays "Copying" while the existing library is brought up to date; the final status is set below.
                    libResult.ErrorMessage = alreadyEx.Message;

                    // Sync schema: add any source columns missing from the existing target library
                    if (!string.IsNullOrEmpty(alreadyEx.ServerRelativeUrl) && def.Columns.Count > 0)
                    {
                        try
                        {
                            var existingListId = await SpService.GetListIdByServerRelativeUrlAsync(
                                TargetUrl.TrimEnd('/'), alreadyEx.ServerRelativeUrl);
                            var createdCols = await _libraryCopyService.AddMissingColumnsAsync(
                                TargetUrl.TrimEnd('/'), existingListId, def.Columns, def.SourceSiteUrl);
                            AddColumnCreationResult(def.Title, $"{TargetUrl.TrimEnd('/')}/{def.Title}", createdCols);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedColumns(def.Title, ex); }
                    }

                    // Existing library: add the content types and views it lacks (nothing it already has is changed).
                    if (!string.IsNullOrEmpty(alreadyEx.ServerRelativeUrl) && EffectiveCopyCustomColumns)
                    {
                        try
                        {
                            var structListId = await SpService.GetListIdByServerRelativeUrlAsync(
                                TargetUrl.TrimEnd('/'), alreadyEx.ServerRelativeUrl);
                            await _libraryCopyService.AddMissingStructureAsync(def, TargetUrl.TrimEnd('/'), structListId, isLibrary: true);
                            AppendViewNotes(libResult, def.Title);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedStructure(def.Title, ex); }
                    }

                    if (CopyPermissions && _permissionCopyService.MatchSource && alreadyEx.ServerRelativeUrl is { Length: > 0 } existingUrl)
                        await CopyListPermissionsAsync(def.SourceListId, () => SpService.GetListIdByServerRelativeUrlAsync(TargetUrl.TrimEnd('/'), existingUrl), def.Title);

                    if (CopyLibraryContent && alreadyEx.DriveId is not { Length: > 0 })
                    {
                        libResult.Status        = CopyStatus.Failed;
                        libResult.ErrorMessage += Loc.T("VM_FileCopySkippedRootId");
                    }
                    if (CopyLibraryContent && alreadyEx.DriveId is { Length: > 0 })
                    {
                        StatusMessage = Loc.T("VM_CopyingFilesIntoExisting", def.Title);

                        var newLibRoot = await SpService.GetLibraryRootItemIdAsync(alreadyEx.DriveId);
                        if (newLibRoot == null)
                        {
                            libResult.Status        = CopyStatus.Failed;
                            libResult.ErrorMessage += Loc.T("VM_FileCopySkippedRootId");
                        }
                        else
                        {
                            var serverRelUrl = alreadyEx.ServerRelativeUrl ?? string.Empty;
                            var fileJobs = new List<CopyJob>
                            {
                                new CopyJob
                                {
                                    SourceDriveId                  = def.SourceDriveId,
                                    SourceItemId                   = "root",
                                    SourceName                     = def.Title,
                                    SourceSiteUrl                  = def.SourceSiteUrl,
                                    SourceDisplayPath              = $"{def.SourceSiteUrl}/{def.Title}",
                                    TargetDriveId                  = alreadyEx.DriveId,
                                    TargetParentItemId             = newLibRoot,
                                    TargetSiteId                   = TargetSiteId,
                                    TargetSiteUrl                  = TargetUrl.TrimEnd('/'),
                                    TargetDisplayPath              = $"{TargetUrl.TrimEnd('/')}/{def.Title}",
                                    TargetLibraryServerRelativeUrl = serverRelUrl,
                                    IsFolder                       = true,
                                    IsLibrary                      = true,
                                    ColumnMappings                 = [.. ColumnMappings],
                                    IncludeOnlyPaths               = _pair.Selection?.PathsFor(def.Title),
                                }
                            };

                            _bulkFieldCache = [];
                            _sourceMetaCache = [];
                            var existLibPermFlags = new Dictionary<string, bool>();
                            try
                            {
                                if (EffectiveCopyCustomColumns)
                                {
                                    var wantsSystemMeta = CopyMode == CopyMode.MigrationApi && PreserveMetadata;
                                    var systemMeta = wantsSystemMeta ? new Dictionary<string, FileMetadata>() : null;
                                    var raw = await SpService.BulkReadCustomFieldsAsync(
                                        def.SourceSiteUrl, def.SourceListId, def.Columns,
                                        systemMetadataOut: systemMeta, ct: _copyCts.Token);
                                    _bulkFieldCache = raw.ToDictionary(
                                        kvp => $"{def.SourceListId}:{kvp.Key}", kvp => kvp.Value);
                                    if (systemMeta != null)
                                        _sourceMetaCache = systemMeta.ToDictionary(
                                            kvp => $"{def.SourceListId}:{kvp.Key}", kvp => kvp.Value);
                                }
                                if (CopyPermissions)
                                    existLibPermFlags = await SpService.BulkReadPermissionFlagsAsync(
                                        def.SourceSiteUrl, def.SourceListId, _copyCts.Token);
                            }
                            catch (Exception ex) { ReportBulkReadFailure(def.SourceSiteUrl, ex); }

                            int versionLimit = CopyVersions && !CopyAllVersions ? MaxVersions : 0;
                            await _copyService.ExecuteAsync(
                                fileJobs, CopyResults,
                                new CopyRunOptions
                                {
                                    OverwriteMode         = OverwriteMode,
                                    CopyVersions          = CopyVersions,
                                    MaxParallel           = MaxParallelCopies,
                                    MaxVersions           = versionLimit,
                                    CopyMode              = CopyMode,
                                    OnMetadataDone        = MakeMetadataProgress(),
                                    CopyCustomColumns     = EffectiveCopyCustomColumns,
                                    ColumnMappings        = [.. ColumnMappings],
                                    BulkFieldCache        = _bulkFieldCache,
                                    PreserveMetadata      = PreserveMetadata,
                                    ReapplyFolderMetadata = ReapplyFolderMetadataEveryRun,
                                    AutoFixNames          = AutoFixNames,
                                    Filter                = Filter,
                                    CopyPermissions       = CopyPermissions,
                                    PermissionService     = CopyPermissions ? _permissionCopyService : null,
                                    PermissionFlags       = existLibPermFlags,
                                    SourceMetaCache       = _sourceMetaCache,
                                },
                                _copyCts.Token);
                        }
                        StatusMessage = string.Empty;
                    }
                    if (libResult.Status != CopyStatus.Failed)
                        libResult.Status = CopyStatus.Skipped;
                    MarkExistingUpdated(libResult, alreadyEx.Message, !string.IsNullOrEmpty(alreadyEx.ServerRelativeUrl) && EffectiveCopyCustomColumns);
                }
                catch (OperationCanceledException)
                {
                    // Not a failed library: the run was canceled while it was being copied.
                    libResult.Status       = CopyStatus.Cancelled;
                    libResult.ErrorMessage = Loc.T("Svc_Cancelled");
                    throw;
                }
                catch (Exception ex)
                {
                    libResult.Status       = CopyStatus.Failed;
                    libResult.ErrorMessage = ex.Message;
                }
            }

            // For Library scope: copy any selected custom lists (Tasks, Calendars, etc.).
            // Lists that others look up are copied first, so the referencing lists' lookup values resolve.
            foreach (var (def, baseTemplate, sourceNode) in OrderByLookupDependency(listDefinitions, x => x.Def))
            {
                _copyCts.Token.ThrowIfCancellationRequested();

                // Determine copy mode for this list node.
                // isItemsOnly: IsChecked == null — copy all items, skip structure creation, use SelectedTargetList.
                // isPartialSelection: IsChecked == false with individual children checked — copy those items only.
                var isItemsOnly       = sourceNode?.IsChecked == null;
                var loadedItems       = sourceNode?.Children.Where(c => c.Type == NodeType.ListItem).ToList() ?? [];
                var selectedItemIds   = loadedItems.Where(c => c.IsChecked == true).Select(c => c.Id).ToHashSet();
                // Items-only ticks every loaded item (the check cascades down), so a user who then
                // UNCHECKS some of them is narrowing the selection — honoring only that subset. Before,
                // items-only ignored the children entirely and copied every item in the list.
                var narrowedItemsOnly  = isItemsOnly && selectedItemIds.Count > 0 && selectedItemIds.Count < loadedItems.Count;
                var isPartialSelection = selectedItemIds.Count > 0 && (!isItemsOnly || narrowedItemsOnly);
                var needsItemCopy      = CopyLibraryContent || isPartialSelection || isItemsOnly;

                var listResult = new CopyResult
                {
                    FileName          = def.Title,
                    SourcePath        = $"{SourceUrl.TrimEnd('/')}/{def.Title}",
                    TargetPath        = $"{TargetUrl.TrimEnd('/')}/{def.Title}",
                    Status            = CopyStatus.Copying,
                    IsLibraryCreation = true,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(listResult));

                // This list's own destination on the Target step (null for whole-list copies).
                var itemDest = sourceNode?.DestinationList;
                var itemDestTitle = (isPartialSelection || isItemsOnly) && itemDest != null
                    ? sourceNode!.EffectiveDestinationName : null;

                try
                {
                    StatusMessage = Loc.T("VM_CopyingList", def.Title);
                    string targetListId;
                    if ((isPartialSelection || isItemsOnly) && itemDest != null)
                    {
                        // Items-only or partial selection: create a new list or use this list's chosen destination.
                        if (sourceNode!.IsCreatingNewDestination)
                        {
                            // The Target step is the single authority for each list's destination
                            // name; the preview's Destination Name column mirrors it read-only.
                            def.Title    = sourceNode.EffectiveDestinationName;
                            targetListId = await _libraryCopyService.CreateCustomListAsync(
                                TargetUrl.TrimEnd('/'), TargetSiteId, def, baseTemplate);
                            AppendViewNotes(listResult, def.Title);
                        }
                        else
                        {
                            targetListId = itemDest.Id;
                        }
                        if (CopyCustomColumns && def.Columns.Count > 0)
                        {
                            var colTitle = sourceNode.IsCreatingNewDestination ? def.Title : itemDest.Title;
                            try
                            {
                                var createdCols = await _libraryCopyService.AddMissingColumnsAsync(
                                    TargetUrl.TrimEnd('/'), targetListId, def.Columns, def.SourceSiteUrl);
                                AddColumnCreationResult(colTitle, $"{TargetUrl.TrimEnd('/')}/{colTitle}", createdCols);
                            }
                            catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedColumns(colTitle, ex); }
                        }
                    }
                    else
                    {
                        targetListId = await _libraryCopyService.CreateCustomListAsync(
                            TargetUrl.TrimEnd('/'), TargetSiteId, def, baseTemplate);
                        AppendViewNotes(listResult, def.Title);
                    }

                    if (CopyPermissions)
                        await CopyListPermissionsAsync(def.SourceListId, () => Task.FromResult(targetListId), def.Title);

                    if (needsItemCopy)
                        await CopyListItemsAsync(targetListId, def, selectedItemIds, isPartialSelection, listResult, itemDestTitle);

                    if (listResult.Status != CopyStatus.Failed)
                        listResult.Status = CopyStatus.Success;
                }
                catch (OperationCanceledException) { throw; }
                catch (LibraryAlreadyExistsException alreadyEx)
                {
                    // Stays "Copying" while the existing list is brought up to date; the final status is set below.
                    listResult.ErrorMessage = alreadyEx.Message;

                    if (!string.IsNullOrEmpty(alreadyEx.ListId) && def.Columns.Count > 0)
                    {
                        try
                        {
                            var createdCols = await _libraryCopyService.AddMissingColumnsAsync(
                                TargetUrl.TrimEnd('/'), alreadyEx.ListId, def.Columns, def.SourceSiteUrl);
                            AddColumnCreationResult(def.Title, $"{TargetUrl.TrimEnd('/')}/{def.Title}", createdCols);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedColumns(def.Title, ex); }
                    }

                    // Existing list: add the content types and views it lacks (nothing it already has is changed).
                    if (!string.IsNullOrEmpty(alreadyEx.ListId) && EffectiveCopyCustomColumns)
                    {
                        try
                        {
                            await _libraryCopyService.AddMissingStructureAsync(def, TargetUrl.TrimEnd('/'), alreadyEx.ListId, isLibrary: false);
                            AppendViewNotes(listResult, def.Title);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedStructure(def.Title, ex); }
                    }

                    if (CopyPermissions && _permissionCopyService.MatchSource && alreadyEx.ListId is { Length: > 0 } existingId)
                        await CopyListPermissionsAsync(def.SourceListId, () => Task.FromResult(existingId), def.Title);

                    if (needsItemCopy && !string.IsNullOrEmpty(alreadyEx.ListId))
                        await CopyListItemsAsync(alreadyEx.ListId, def, selectedItemIds, isPartialSelection, listResult, itemDestTitle);

                    if (listResult.Status != CopyStatus.Failed)
                        listResult.Status = CopyStatus.Skipped;
                    MarkExistingUpdated(listResult, alreadyEx.Message, !string.IsNullOrEmpty(alreadyEx.ListId) && EffectiveCopyCustomColumns);
                }
                catch (Exception ex)
                {
                    listResult.Status       = CopyStatus.Failed;
                    listResult.ErrorMessage = ex.Message;
                }
            }
            StatusMessage = string.Empty;

            // For Site scope: also copy Site Pages (excluded from the Drives API, so not
            // captured by ReadAllLibraryDefinitionsAsync). The target Site Pages library
            // always exists — no creation step needed, just copy pages into it.
            if (IsSiteScope && CopyLibraryContent)
            {
                _copyCts.Token.ThrowIfCancellationRequested();
                StatusMessage = Loc.T("VM_CopyingSitePages");
                try
                {
                    var srcSitePages = await SpService.GetSitePagesLibraryAsync(SourceSiteId, SourceUrl.TrimEnd('/'));
                    var tgtSitePages = await SpService.GetSitePagesLibraryAsync(TargetSiteId, TargetUrl.TrimEnd('/'));

                    if (srcSitePages == null && await SpService.HasNoSitePagesAsync(SourceUrl.TrimEnd('/')))
                        PushActivity(Loc.T("VM_SitePagesNone", SourceUrl.TrimEnd('/')));   // an old site without modern pages: nothing is missing
                    else if (srcSitePages == null || tgtSitePages == null)
                        AddFailedPart("SitePages", $"{TargetUrl.TrimEnd('/')}/SitePages",
                            Loc.T("VM_SitePagesMissing", srcSitePages == null ? SourceUrl.TrimEnd('/') : TargetUrl.TrimEnd('/')));
                    else
                    {
                        // Every folder of the library, not only its top level. A folder that cannot be read is a failed row; the others go on.
                        var pages   = new List<(SharePointNode Page, string Folder)>();
                        var folders = new Queue<(string Id, string Path)>([(srcSitePages.Id, string.Empty)]);
                        while (folders.TryDequeue(out var folder))
                        {
                            _copyCts.Token.ThrowIfCancellationRequested();
                            try
                            {
                                foreach (var child in await SpService.GetChildrenAsync(srcSitePages.DriveId, folder.Id, srcSitePages.SiteId, srcSitePages.SiteUrl))
                                {
                                    if (child.Type == NodeType.File) pages.Add((child, folder.Path));
                                    else folders.Enqueue((child.Id, folder.Path.Length == 0 ? child.Name : $"{folder.Path}/{child.Name}"));
                                }
                            }
                            catch (Exception ex) when (folder.Path.Length > 0 && !(ex is OperationCanceledException && _copyCts.Token.IsCancellationRequested))
                            {
                                AddFailedPart($"SitePages/{folder.Path}", $"{TargetUrl.TrimEnd('/')}/SitePages/{folder.Path}", Loc.T("VM_SitePagesWarning", ex.Message));
                            }
                        }

                        var pageJobs = pages
                            .Select(entry => (p: entry.Page, folder: entry.Folder, rel: entry.Folder.Length == 0 ? entry.Page.Name : $"{entry.Folder}/{entry.Page.Name}"))
                            .Select(x => new CopyJob
                            {
                                SourceDriveId                  = srcSitePages.DriveId,
                                SourceItemId                   = x.p.Id,
                                SourceName                     = x.p.Name,
                                SourceSiteUrl                  = SourceUrl.TrimEnd('/'),
                                SourceDisplayPath              = $"{SourceUrl.TrimEnd('/')}/SitePages/{x.rel}",
                                TargetDriveId                  = tgtSitePages.DriveId,
                                TargetParentItemId             = tgtSitePages.Id,
                                TargetSubFolderPath            = x.folder,
                                TargetSiteId                   = TargetSiteId,
                                TargetSiteUrl                  = TargetUrl.TrimEnd('/'),
                                TargetDisplayPath              = $"{TargetUrl.TrimEnd('/')}/SitePages/{x.rel}",
                                TargetLibraryServerRelativeUrl = tgtSitePages.ServerRelativePath ?? string.Empty,
                                IsFolder                       = false,
                                IsPage                         = x.p.Name.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase),
                            })
                            .ToList();

                        if (pageJobs.Count > 0)
                        {
                            // Pre-add result rows — non-folder jobs are not dynamically added during execution
                            foreach (var pj in pageJobs)
                            {
                                var pr = new CopyResult
                                {
                                    FileName   = pj.SourceName,
                                    SourcePath = pj.SourceDisplayPath,
                                    TargetPath = pj.TargetDisplayPath,
                                };
                                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(pr));
                            }

                            // Build field cache for any custom columns on the Site Pages library
                            var pageBulkCache   = new Dictionary<string, Dictionary<string, object?>>();
                            var pagePermFlags   = new Dictionary<string, bool>();
                            if (srcSitePages.ServerRelativePath != null)
                            {
                                try
                                {
                                    var pagesListId = await SpService.GetListIdByServerRelativeUrlAsync(
                                        SourceUrl.TrimEnd('/'), srcSitePages.ServerRelativePath);
                                    if (EffectiveCopyCustomColumns)
                                    {
                                        var pageCols = await SpService.GetLibraryColumnsAsync(
                                            SourceUrl.TrimEnd('/'), pagesListId);
                                        if (pageCols.Count > 0)
                                        {
                                            // BulkReadCustomFieldsAsync keys its result by bare item ID;
                                            // CopyService's lookup (ApplyCustomColumnsIfAny) uses the
                                            // composite "{listId}:{itemId}" key the library-scope call
                                            // sites already re-key to (see the def.SourceListId path
                                            // above) — without this, every lookup here missed and page
                                            // custom columns silently never applied, with no error.
                                            var rawPageFields = await SpService.BulkReadCustomFieldsAsync(
                                                SourceUrl.TrimEnd('/'), pagesListId, pageCols,
                                                ct: _copyCts.Token);
                                            pageBulkCache = rawPageFields.ToDictionary(
                                                kvp => $"{pagesListId}:{kvp.Key}", kvp => kvp.Value);
                                        }
                                    }
                                    if (CopyPermissions)
                                        pagePermFlags = await SpService.BulkReadPermissionFlagsAsync(
                                            SourceUrl.TrimEnd('/'), pagesListId, _copyCts.Token);
                                }
                                catch (Exception ex) { ReportBulkReadFailure(SourceUrl, ex); }
                            }

                            await _copyService.ExecuteAsync(
                                pageJobs, CopyResults,
                                new CopyRunOptions
                                {
                                    OverwriteMode         = OverwriteMode,
                                    CopyVersions          = false,
                                    MaxParallel           = MaxParallelCopies,
                                    MaxVersions           = 0,
                                    CopyMode              = CopyMode.EnhancedRest,
                                    OnMetadataDone        = MakeMetadataProgress(),
                                    CopyPages             = true,
                                    RemapPageWebPartUrls  = RemapPageWebPartUrls,
                                    PreserveMetadata      = PreserveMetadata,
                                    ReapplyFolderMetadata = ReapplyFolderMetadataEveryRun,
                                    AutoFixNames          = AutoFixNames,
                                    Filter                = Filter,
                                    CopyCustomColumns     = EffectiveCopyCustomColumns,
                                    ColumnMappings        = [.. ColumnMappings],
                                    BulkFieldCache        = pageBulkCache,
                                    CopyPermissions       = CopyPermissions,
                                    PermissionService     = CopyPermissions ? _permissionCopyService : null,
                                    PermissionFlags       = pagePermFlags,
                                },
                                _copyCts.Token);
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    // this message was cleared straight away, so a site whose pages were never copied looked complete
                    AddFailedPart("SitePages", $"{TargetUrl.TrimEnd('/')}/SitePages", Loc.T("VM_SitePagesWarning", ex.Message));
                }
                StatusMessage = string.Empty;
            }

            // Site scope: lookup site columns, now that the lists they point at exist on the target.
            if (IsSiteScope && CopySiteDefinitions)
            {
                _copyCts.Token.ThrowIfCancellationRequested();
                try
                {
                    var lookupNotes = await _libraryCopyService.CopySiteLookupColumnsAsync(
                        SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'), _copyCts.Token);
                    if (lookupNotes.Count > 0)
                    {
                        var lookupResult = new CopyResult
                        {
                            FileName     = Loc.T("VM_SiteLookupColumns"),
                            SourcePath   = SourceUrl.TrimEnd('/'),
                            TargetPath   = TargetUrl.TrimEnd('/'),
                            Status       = CopyStatus.Success,
                            ErrorMessage = string.Join("; ", lookupNotes.Take(5)),
                        };
                        System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(lookupResult));
                    }
                }
                catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedPart(Loc.T("VM_SiteLookupColumns"), TargetUrl.TrimEnd('/'), ex.Message); }
            }
            // Navigation (Quick Launch and Top Navigation) is copied with the site structure above (LibraryCopyService.CopySiteStructureAsync):
            // it only adds nodes the target does not have and reports each failure. A second pass that deleted every target node first
            // used to run here; it lost the target's own nodes and reported Success when node creation failed.
    }

    // Adds what could not be copied of the list's/library's views (filled in when the list was created) to its result line.
    // A list or library that already existed is normally reported as skipped (only what it lacked was added). With "Update existing
    // lists" on, its structure was brought in line with the source, so it is reported as a success that says so.
    private void MarkExistingUpdated(CopyResult result, string existsMessage, bool structureApplied)
    {
        if (!UpdateExistingStructure || !structureApplied || result.Status == CopyStatus.Failed) return;
        result.Status = CopyStatus.Success;
        var rest = result.ErrorMessage ?? string.Empty;
        if (rest.StartsWith(existsMessage, StringComparison.Ordinal)) rest = rest[existsMessage.Length..].TrimStart();
        result.ErrorMessage = string.IsNullOrEmpty(rest) ? Loc.T("VM_ExistingUpdated") : Loc.T("VM_ExistingUpdated") + " " + rest;
    }

    private void AppendViewNotes(CopyResult result, string title)
    {
        var notes = _libraryCopyService.ViewFailuresFor(title, TargetUrl);
        if (notes.Count == 0) return;
        var text = Loc.T("VM_ViewsNotes", notes.Count, string.Join("; ", notes.Take(3)));
        result.ErrorMessage = string.IsNullOrEmpty(result.ErrorMessage) ? text : result.ErrorMessage + " " + text;
    }

    private sealed record SiteListInfo(string Id, string Title, int BaseTemplate, LibraryDefinition? Def, string? ReadError);

    // Orders lists so each one comes after every list its Lookup columns point at (depth-first
    // over source list GUIDs, taken from each definition's SourceListId). A cycle just stops
    // recursing — those lists keep their given order. Entries with no definition go last.
    private static List<T> OrderByLookupDependency<T>(List<T> items, Func<T, LibraryDefinition?> defOf)
    {
        static string Norm(string? id) => (id ?? string.Empty).Trim('{', '}').ToLowerInvariant();

        var byId = new Dictionary<string, T>();
        foreach (var l in items.Where(l => defOf(l) != null))
            byId.TryAdd(Norm(defOf(l)!.SourceListId), l);

        var ordered = new List<T>();
        var visited = new HashSet<string>();
        void Visit(T l)
        {
            if (!visited.Add(Norm(defOf(l)!.SourceListId))) return;
            foreach (var col in defOf(l)!.Columns.Where(c => SpColumnDef.IsLookupType(c.FieldType) && !string.IsNullOrEmpty(c.LookupListId)))
                if (byId.TryGetValue(Norm(col.LookupListId), out var dep))
                    Visit(dep);
            ordered.Add(l);
        }

        foreach (var l in items.Where(l => defOf(l) != null)) Visit(l);
        ordered.AddRange(items.Where(l => defOf(l) == null));
        return ordered;
    }

    // Site scope: copy custom lists (Tasks, Calendars, Announcements, etc.). Shells were already
    // created by the structure pass (preLists); a list missing from it is created here, which also
    // surfaces the real error / already-exists case for it.
    private async Task CopySiteCustomListsAsync(
        List<SiteListInfo> siteLists,
        Dictionary<string, string> preLists,
        Dictionary<string, List<string>> preColumnFailures)
    {
        _copyCts!.Token.ThrowIfCancellationRequested();
        try
        {
            foreach (var info in siteLists)
            {
                _copyCts.Token.ThrowIfCancellationRequested();
                var (srcListId, listTitle, baseTemplate, definition, readError) = info;

                var listResult = new CopyResult
                {
                    FileName          = listTitle,
                    SourcePath        = $"{SourceUrl.TrimEnd('/')}/{listTitle}",
                    TargetPath        = $"{TargetUrl.TrimEnd('/')}/{listTitle}",
                    Status            = CopyStatus.Copying,
                    IsLibraryCreation = true,
                };
                System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(listResult));

                if (definition == null)
                {
                    listResult.Status       = CopyStatus.Failed;
                    listResult.ErrorMessage = readError;
                    continue;
                }

                try
                {
                    StatusMessage = Loc.T("VM_CopyingList", listTitle);
                    var hasShell     = preLists.TryGetValue(listTitle, out var shellListId);
                    var targetListId = hasShell
                        ? shellListId!
                        : await _libraryCopyService.CreateCustomListAsync(
                            TargetUrl.TrimEnd('/'), TargetSiteId, definition, baseTemplate);
                    var colFailures = hasShell ? preColumnFailures[listTitle] : _libraryCopyService.LastColumnCreationFailures;
                    if (colFailures.Count > 0)
                        listResult.ErrorMessage =
                            Loc.T("VM_ColumnsCouldNotBeCreated", colFailures.Count, string.Join("; ", colFailures.Take(3)));
                    AppendViewNotes(listResult, listTitle);

                    if (CopyPermissions)
                        await CopyListPermissionsAsync(srcListId, () => Task.FromResult(targetListId), listTitle);

                    if (CopyLibraryContent)
                        await CopyListItemsAsync(targetListId, definition, [], false, listResult);

                    if (listResult.Status != CopyStatus.Failed)
                        listResult.Status = CopyStatus.Success;
                }
                catch (OperationCanceledException) { throw; }
                catch (LibraryAlreadyExistsException alreadyEx)
                {
                    // Stays "Copying" while the existing list is brought up to date; the final status is set below.
                    listResult.ErrorMessage = alreadyEx.Message;

                    if (!string.IsNullOrEmpty(alreadyEx.ListId) && definition.Columns.Count > 0)
                    {
                        try
                        {
                            var createdCols = await _libraryCopyService.AddMissingColumnsAsync(
                                TargetUrl.TrimEnd('/'), alreadyEx.ListId, definition.Columns, definition.SourceSiteUrl);
                            AddColumnCreationResult(listTitle, $"{TargetUrl.TrimEnd('/')}/{listTitle}", createdCols);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedColumns(listTitle, ex); }
                    }

                    // Existing list: add the content types and views it lacks (nothing it already has is changed).
                    if (!string.IsNullOrEmpty(alreadyEx.ListId) && EffectiveCopyCustomColumns)
                    {
                        try
                        {
                            await _libraryCopyService.AddMissingStructureAsync(definition, TargetUrl.TrimEnd('/'), alreadyEx.ListId, isLibrary: false);
                            AppendViewNotes(listResult, definition.Title);
                        }
                        catch (Exception ex) when (!_copyCts.IsCancellationRequested) { AddFailedStructure(definition.Title, ex); }
                    }

                    if (CopyPermissions && _permissionCopyService.MatchSource && alreadyEx.ListId is { Length: > 0 } existingId)
                        await CopyListPermissionsAsync(srcListId, () => Task.FromResult(existingId), listTitle);

                    if (CopyLibraryContent && !string.IsNullOrEmpty(alreadyEx.ListId))
                        await CopyListItemsAsync(alreadyEx.ListId, definition, [], false, listResult);

                    if (listResult.Status != CopyStatus.Failed)
                        listResult.Status = CopyStatus.Skipped;
                    MarkExistingUpdated(listResult, alreadyEx.Message, !string.IsNullOrEmpty(alreadyEx.ListId) && EffectiveCopyCustomColumns);
                }
                catch (Exception ex)
                {
                    listResult.Status       = CopyStatus.Failed;
                    listResult.ErrorMessage = ex.Message;
                }
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { AddFailedPart(Loc.T("VM_ListsRowTitle"), TargetUrl.TrimEnd('/'), Loc.T("VM_ListCopyWarning", ex.Message)); }
        StatusMessage = string.Empty;
    }

    // Copies items from a source list into an already-resolved target list.
    // Fetches live target columns (bypassing cache) and resolves source InternalName →
    // target InternalName by direct match first, then display-name fallback. Per-item
    // errors are collected and surfaced on result rather than aborting the whole batch.
    private async Task CopyListItemsAsync(
        string targetListId,
        LibraryDefinition def,
        HashSet<string> selectedItemIds,
        bool isPartialSelection,
        CopyResult listResult,
        string? destinationTitle = null)
    {
        var targetCols       = await SpService.GetLibraryColumnsAsync(TargetUrl.TrimEnd('/'), targetListId, skipCache: true);
        // GroupBy/First: duplicate display names are legal in SharePoint and a plain
        // ToDictionary would throw, aborting the whole list copy.
        var targetByInternal = targetCols
            .GroupBy(c => c.InternalName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var targetByDisplay  = targetCols
            .GroupBy(c => c.DisplayName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

        // Honor mapping-dialog decisions (skip / rename) the same way the file writers do.
        // Item-level copies use the mapping saved for THIS source list; anything else (or a list the user
        // never opened in the dialog) falls back to the shared mapping.
        var listMapping = ListMappingContexts.FirstOrDefault(c =>
            string.Equals(c.SourceListId, def.SourceListId, StringComparison.OrdinalIgnoreCase));
        var mappingLookup = ColumnMapping.BuildTargetNameMap(
            listMapping is { Mappings.Count: > 0 } ? listMapping.Mappings : ColumnMappings);

        // Fetch existing target items to support skip/overwrite by Title.
        // Items are matched by Title, but a title is not unique (and may be blank), so existing target
        // items sharing a title are kept as a queue in Id order and each SOURCE item with that title
        // takes the next one. The old First()-only lookup sent two "Q1" source items to the SAME target
        // item (the second overwrote the first), and never matched a blank title at all — so blank-title
        // items were created again on every run, even in Skip mode. Pairing is positional, so it is exact
        // when the same items are re-run and best-effort for a partial selection.
        var existingTargetItems = await SpService.GetListItemTitlesAsync(
            TargetUrl.TrimEnd('/'), targetListId, _copyCts!.Token);
        // What earlier runs copied is remembered item by item (ListItemMap) and found through that, whatever its title is now. Titles are only
        // for the rest: items copied before the map existed, or by another PC. An item the map knows is never matched by title.
        var itemMap      = ListItemMap.Open(SourceUrl, def.SourceListId ?? string.Empty, TargetUrl, targetListId);
        var claimed      = itemMap.ClaimedTargets();
        var existingById = existingTargetItems.GroupBy(t => t.Id).ToDictionary(g => g.Key, g => g.First());
        var existingByTitle = new Dictionary<string, Queue<(string Id, DateTimeOffset? Modified)>>(StringComparer.OrdinalIgnoreCase);
        foreach (var t in existingTargetItems.Where(t => !claimed.Contains(t.Id)).OrderBy(t => long.TryParse(t.Id, out var n) ? n : long.MaxValue))
        {
            if (!existingByTitle.TryGetValue(t.Title, out var queue))
                existingByTitle[t.Title] = queue = new();
            queue.Enqueue((t.Id, t.Modified));
        }

        var droppedColumns = new List<string>();
        var allItems = await SpService.GetListItemsAsync(
            SourceUrl.TrimEnd('/'), def.SourceListId ?? string.Empty, def.Columns,
            ["HasUniqueRoleAssignments", "ContentTypeId", "Attachments", "FileDirRef", "FileLeafRef", "FSObjType"], _copyCts!.Token, droppedColumns);
        // A column SharePoint said does not exist was left out of the read so the list could still copy.
        // Its values are not copied, so say which column and why instead of letting it vanish silently.
        foreach (var column in droppedColumns)
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(new CopyResult
            {
                FileName          = Loc.T("VM_ColumnFailedTitle", destinationTitle ?? def.Title),
                SourcePath        = string.Empty,
                TargetPath        = $"{TargetUrl.TrimEnd('/')}/{destinationTitle ?? def.Title}",
                Status            = CopyStatus.Failed,
                ErrorMessage      = Loc.T("VM_ColumnNotReadable", column),
                IsLibraryCreation = true,
            }));

        // Items go onto the target list's content type of the same name as their source type.
        var contentTypeMap = await SpService.GetContentTypeIdMapAsync(
            SourceUrl.TrimEnd('/'), def.SourceListId ?? string.Empty, TargetUrl.TrimEnd('/'), targetListId, _copyCts.Token);
        var targetCtFields = await SpService.GetTargetContentTypeFieldsAsync(TargetUrl.TrimEnd('/'), targetListId, _copyCts.Token);

        var items = (isPartialSelection
            ? allItems.Where(i => i.TryGetValue("Id", out var id) && selectedItemIds.Contains(id?.ToString() ?? string.Empty)).ToList()
            : allItems)
            // Id order, to line duplicate titles up with the target queues built above.
            .OrderBy(i => i.TryGetValue("Id", out var oid) && long.TryParse(oid?.ToString(), out var on) ? on : long.MaxValue)
            .ToList();

        var targetListTitle = !string.IsNullOrEmpty(destinationTitle) ? destinationTitle : def.Title;

        // A source item (or one of its versions) with target column names: a direct internal-name match first, then the
        // display name, after the mapping dialog's skip / rename decisions.
        // label ("Fix links"): which item the values being mapped belong to, for the link report
        object FixFieldLinks(SpColumnDef col, object v, string linkItemLabel)
        {
            if (!LinkFixing.Enabled) return v;
            var where = Loc.T("Link_WhereColumn", col.DisplayName);
            if (v is HyperlinkFieldValue link)
                return LinkFixing.FixUrl(link.Url, linkItemLabel, where) is { } newUrl ? link with { Url = newUrl } : v;
            if (col.FieldType == SupportedFieldType.Note && v is string html) return LinkFixing.FixHtml(html, linkItemLabel, where);
            return v;
        }

        // The target column a source column's values go to; null when it is skipped in the mapping dialog or has no counterpart.
        string? TargetNameOf(SpColumnDef col)
        {
            if (mappingLookup.TryGetValue(col.InternalName, out var mapped))
            {
                if (mapped == null) return null; // explicitly skipped in the mapping dialog
                if (targetByInternal.ContainsKey(mapped)) return mapped;
            }
            if (targetByInternal.ContainsKey(col.InternalName)) return col.InternalName;
            return targetByDisplay.TryGetValue(col.DisplayName, out var tc) ? tc.InternalName : null;
        }

        Dictionary<string, object?> MapToTarget(Dictionary<string, object?> source, string label)
        {
            var result = new Dictionary<string, object?>();
            if (source.TryGetValue("Title", out var title) && title != null) result["Title"] = title.ToString();

            foreach (var col in def.Columns)
            {
                if (!source.TryGetValue(col.InternalName, out var v) || v == null) continue;

                if (TargetNameOf(col) is { } targetKey) result[targetKey] = FixFieldLinks(col, v, label);
            }
            return result;
        }

        // ── Folders ──  Created first, parents before children, so each item can go into its own.  A folder's own values, dates and
        // permissions are applied after the items, which would otherwise change them.
        var sourceRoot = await SpService.GetListRootUrlAsync(SourceUrl.TrimEnd('/'), def.SourceListId ?? string.Empty, _copyCts.Token)
            ?? throw new System.Net.Http.HttpRequestException(Loc.T("VM_ListRootUnreadable", def.Title));   // without it every folder would be lost
        static string Text(Dictionary<string, object?> item, string name) => item.TryGetValue(name, out var v) ? v?.ToString() ?? "" : "";
        static bool IsFolder(Dictionary<string, object?> item) => Text(item, "FSObjType") == "1";
        string ParentOf(Dictionary<string, object?> item) =>
            Text(item, "FileDirRef") is var dir && dir.StartsWith(sourceRoot + "/", StringComparison.OrdinalIgnoreCase)
                ? dir[(sourceRoot.Length + 1)..] : "";
        string PathOf(Dictionary<string, object?> folder) =>
            ParentOf(folder) is { Length: > 0 } parent ? $"{parent}/{Text(folder, "FileLeafRef")}" : Text(folder, "FileLeafRef");

        var folderIds      = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);   // path below the list -> target item ID
        var createdFolders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var folderErrors   = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var targetRoot     = string.Empty;
        var neededFolders  = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in items)
        {
            var parts = (IsFolder(item) ? PathOf(item) : ParentOf(item)).Split('/', StringSplitOptions.RemoveEmptyEntries);
            for (var i = 1; i <= parts.Length; i++) neededFolders.Add(string.Join('/', parts.Take(i)));
        }
        if (neededFolders.Count > 0)
        {
            var target = TargetUrl.TrimEnd('/');
            targetRoot = await SpService.GetListRootUrlAsync(target, targetListId, _copyCts.Token)
                ?? throw new System.Net.Http.HttpRequestException(Loc.T("VM_ListRootUnreadable", targetListTitle));
            folderIds  = await SpService.GetListFoldersAsync(target, targetListId, targetRoot, _copyCts.Token);
            var sourceFolders = allItems.Where(IsFolder)
                .GroupBy(PathOf, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            if (neededFolders.Any(p => !folderIds.ContainsKey(p)))
                await SpService.EnableListFolderCreationAsync(target, targetListId, _copyCts.Token);
            foreach (var path in neededFolders.OrderBy(p => p.Count(c => c == '/')).ThenBy(p => p, StringComparer.OrdinalIgnoreCase))
            {
                if (folderIds.ContainsKey(path)) continue;
                _copyCts.Token.ThrowIfCancellationRequested();
                var slash  = path.LastIndexOf('/');
                var parent = slash < 0 ? "" : path[..slash];
                if (folderErrors.TryGetValue(parent, out var parentError)) { folderErrors[path] = parentError; continue; }
                var typeId = sourceFolders.TryGetValue(path, out var source) && contentTypeMap.TryGetValue(Text(source, "ContentTypeId"), out var type)
                    ? type.TargetId : null;
                try
                {
                    folderIds[path] = await SpService.CreateListFolderAsync(target, targetListId,
                        parent.Length > 0 ? $"{targetRoot}/{parent}" : targetRoot, path[(slash + 1)..], typeId, _copyCts.Token);
                    createdFolders.Add(path);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { folderErrors[path] = ex.Message; listResult.Status = CopyStatus.Failed; }
            }
        }
        var folderItemIds = folderIds.Values.ToHashSet();

        // Several items at a time (each takes a handful of requests), but the next one starts only once this one's item exists at the target, so
        // the new items get their IDs, and with them the list's usual order, in the order of the source.
        var slots   = Math.Clamp(MaxParallelCopies, 1, 6);
        using var gate = new SemaphoreSlim(slots);
        var running = new List<Task>();
        try
        {
            foreach (var item in items.Where(i => !IsFolder(i)))
            {
                await gate.WaitAsync(_copyCts.Token);
                if (running.Count > 200) { await Task.WhenAll(running.Where(t => t.IsCompleted)); running.RemoveAll(t => t.IsCompletedSuccessfully); }
                var placed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
                async Task RunAsync()
                {
                    try { await CopyItemAsync(item, placed); }
                    finally { gate.Release(); }
                }
                var task = RunAsync();
                running.Add(task);
                await Task.WhenAny(placed.Task, task);
            }
            await Task.WhenAll(running);
            // the deepest first: writing to a folder can touch the one above it
            foreach (var folder in items.Where(IsFolder).OrderByDescending(f => PathOf(f).Count(c => c == '/')))
                await CopyItemAsync(folder, new TaskCompletionSource());
        }
        finally
        {
            try { await Task.WhenAll(running); } catch (Exception) { /* thrown above already, or the run was canceled */ }
            lock (itemMap) itemMap.Save();   // also when the run is canceled: what was copied is copied
        }

        // The next item of this title that is not a folder.
        (string Id, DateTimeOffset? Modified)? NextItem(Queue<(string Id, DateTimeOffset? Modified)> queue)
        {
            while (queue.Count > 0)
                if (queue.Dequeue() is var next && !folderItemIds.Contains(next.Id)) return next;
            return null;
        }

        async Task CopyItemAsync(Dictionary<string, object?> item, TaskCompletionSource placed)
        {
            _copyCts.Token.ThrowIfCancellationRequested();

            var itemTitle = item.TryGetValue("Title", out var titleVal) ? titleVal?.ToString() : null;
            var itemId    = item.TryGetValue("Id",    out var iidVal)   ? iidVal?.ToString()   : "?";
            var isFolder  = IsFolder(item);
            var folderPath = isFolder ? PathOf(item) : ParentOf(item);
            var newFolder = isFolder && createdFolders.Contains(folderPath);   // made just now: to be filled in, whatever the overwrite choice
            var rowLabel  = itemTitle ?? (isFolder ? Text(item, "FileLeafRef") : Loc.T("VM_ItemLabel", itemId));
            var linkItemLabel = $"{(!string.IsNullOrEmpty(destinationTitle) ? destinationTitle : def.Title)}: {rowLabel}";

            var itemResult = new CopyResult
            {
                FileName   = rowLabel,
                SourcePath = $"{SourceUrl.TrimEnd('/')}/{def.Title}",
                TargetPath = $"{TargetUrl.TrimEnd('/')}/{targetListTitle}",
                Status     = CopyStatus.Copying,
            };
            System.Windows.Application.Current.Dispatcher.Invoke(() => CopyResults.Add(itemResult));

            var fields = MapToTarget(item, linkItemLabel);
            // Columns that are blank at the source, so an old (or default) value does not stay on the copy.  One that could not be read is not blank.
            var blankFields = def.Columns.Where(c => item.TryGetValue(c.InternalName, out var v) && v == null)
                .Select(TargetNameOf).OfType<string>().Where(n => !fields.ContainsKey(n)).ToList();
            // On the target type of the same name, but only when that type carries every column being written (a column the
            // type lacks is not stored; column links cannot be added over REST).
            if (item.TryGetValue("ContentTypeId", out var srcCtId) && srcCtId?.ToString() is { Length: > 0 } srcCt &&
                contentTypeMap.TryGetValue(srcCt, out var targetCt) &&
                targetCtFields.TryGetValue(targetCt.Name, out var ctColumns) &&
                fields.Keys.All(ctColumns.Contains))
                fields["ContentTypeId"] = targetCt.TargetId;

            string? createdDate  = PreserveMetadata && item.TryGetValue("Created",  out var cd) ? cd?.ToString() : null;
            string? modifiedDate = PreserveMetadata && item.TryGetValue("Modified", out var md) ? md?.ToString() : null;
            string? createdByEmail  = PreserveMetadata && item.TryGetValue("AuthorEmail", out var ae) ? ae?.ToString() : null;
            string? modifiedByEmail = PreserveMetadata && item.TryGetValue("EditorEmail", out var ee) ? ee?.ToString() : null;

            // The item this one was copied to before; one that was deleted at the target since is created again.
            // Otherwise by title: a blank/missing source title matches the target's blank-title items (stored under "").
            (string Id, DateTimeOffset? Modified)? existing;
            lock (itemMap) existing =
                isFolder   // a folder is found by its path, never by its title
                    ? folderIds.TryGetValue(folderPath, out var folderId)
                        ? (folderId, existingById.TryGetValue(folderId, out var folderItem) ? folderItem.Modified : null) : null
                : itemId != null && itemMap.TargetOf(itemId) is { } mappedTarget
                    ? existingById.TryGetValue(mappedTarget, out var mappedItem) ? (mappedItem.Id, mappedItem.Modified) : null
                : existingByTitle.TryGetValue(itemTitle ?? string.Empty, out var matchQueue) && NextItem(matchQueue) is { } byTitle
                    ? byTitle : null;
            // An item already at the target (skipped or updated) is the copy of this one too, for lookups.
            if (existing is { } alreadyThere) { Remember(alreadyThere.Id); placed.TrySetResult(); }
            void Remember(string targetId)
            {
                if (!int.TryParse(targetId, out var targetNo) || !int.TryParse(itemId, out var itemNo)) return;
                SpService.RecordCopiedItem(targetListId, itemNo, targetNo);   // lookup values pointing at it are resolved through this
                lock (itemMap) itemMap.Set(itemId!, targetId);
            }
            string? attachmentProblem = null;
            var steps = new SharePointService.ItemSteps(
                Created: id => { Remember(id); placed.TrySetResult(); },
                BeforeDates: async id =>
                {
                    if (itemId != null && item.TryGetValue("Attachments", out var has) && has is true)
                        attachmentProblem = await SpService.CopyAttachmentsAsync(SourceUrl.TrimEnd('/'), def.SourceListId ?? string.Empty, itemId,
                            TargetUrl.TrimEnd('/'), targetListId, id, existing != null && !newFolder, _copyCts.Token);
                });
            var hasUniquePerms = item.TryGetValue("HasUniqueRoleAssignments", out var hurv) && hurv is true;
            async Task CopyItemPermissionsAsync(string targetItemId, bool existed)
            {
                // An item that inherits on the source has nothing to copy; only one that was there before can have access of its own to take away.
                if (itemId == null || (!hasUniquePerms && !(existed && hurv is false && _permissionCopyService.MatchSource))) return;
                try
                {
                    var perm = await _permissionCopyService.CopyObjectPermissionsAsync(
                        SourceUrl.TrimEnd('/'), TargetUrl.TrimEnd('/'),
                        $"web/lists('{def.SourceListId}')/items({itemId})",
                        $"web/lists('{targetListId}')/items({targetItemId})",
                        hasUniquePerms, rowLabel, _copyCts.Token);
                    if (perm.HasActivity) AddPermissionResult(perm, itemResult.TargetPath, itemResult);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception permEx)
                {
                    // The item itself copied, so this stays non-fatal — but show it on the row.
                    itemResult.PermissionStatus  = CopyStatus.Failed;
                    itemResult.PermissionDetails = Loc.T("Svc_PermException", permEx.Message);
                }
            }
            try
            {
                if (folderPath.Length > 0 && folderErrors.TryGetValue(folderPath, out var folderError))
                    throw new InvalidOperationException(folderError);   // never put at the top level instead
                var folderUrl = !isFolder && folderPath.Length > 0 ? $"{targetRoot}/{folderPath}" : null;
                string? resolvedTargetItemId = existing?.Id;
                if (existing != null)
                {
                    if (!newFolder && OverwriteMode is Models.OverwriteMode.Skip or Models.OverwriteMode.KeepBoth)
                    {
                        itemResult.Status       = CopyStatus.Skipped;
                        itemResult.ErrorMessage = Loc.T("VM_AlreadyExists");
                        return;
                    }
                    if (!newFolder && OverwriteMode == Models.OverwriteMode.IfNewer)
                    {
                        var srcModified = item.TryGetValue("Modified", out var sm) && sm is string sms &&
                                          DateTimeOffset.TryParse(sms, out var smv) ? smv : (DateTimeOffset?)null;
                        if (srcModified is { } sv && existing.Value.Modified is { } tv &&
                            TimestampComparer.IsUpToDate(sv, tv))
                        {
                            itemResult.Status       = CopyStatus.Skipped;
                            itemResult.ErrorMessage = CopyResult.UpToDate;
                            // the item is the same, its permissions may not be
                            if (_permissionCopyService.MatchSource) await CopyItemPermissionsAsync(existing.Value.Id, existed: true);
                            return;
                        }
                    }
                    if (string.IsNullOrEmpty(itemTitle) && existingById.TryGetValue(existing.Value.Id, out var titled) && titled.Title.Length > 0) blankFields.Add("Title");
                    var updateFieldError = await SpService.UpdateListItemAsync(
                        TargetUrl.TrimEnd('/'), targetListId, existing.Value.Id,
                        fields, createdDate, modifiedDate,
                        _copyCts.Token, createdByEmail, modifiedByEmail, blankFields, steps);
                    itemResult.Status       = CopyStatus.Success;
                    itemResult.ErrorMessage = newFolder
                        ? (updateFieldError != null ? Loc.T("VM_FieldWarning", updateFieldError) : null)
                        : updateFieldError != null ? Loc.T("VM_UpdatedFieldWarning", updateFieldError) : Loc.T("VM_Updated");
                }
                else
                {
                    // Version history is replayed for items this run creates (an existing target item keeps its own history).
                    string? newItemId = null, createFieldError = null, historyWarning = null;
                    var replayed = false;
                    var versionLimit = ListItemVersionLimit;
                    if (versionLimit > 0 && itemId != null)
                    {
                        try
                        {
                            var srcVersions = await SpService.GetListItemVersionsAsync(
                                SourceUrl.TrimEnd('/'), def.SourceListId ?? string.Empty, itemId, def.Columns, _copyCts.Token);
                            if (srcVersions.Count > 1)
                            {
                                if (srcVersions.Count > versionLimit)
                                    srcVersions = srcVersions.Skip(srcVersions.Count - versionLimit).ToList();
                                itemResult.VersionsTotal = srcVersions.Count;
                                var mappedVersions = srcVersions.Select(sv => sv with { Fields = MapToTarget(sv.Fields, linkItemLabel) }).ToList();
                                var (historyId, historyIssues, historyCopied) = await SpService.CreateListItemWithHistoryAsync(
                                    TargetUrl.TrimEnd('/'), targetListId, mappedVersions, fields,
                                    createdDate, modifiedDate, PreserveMetadata, _copyCts.Token, createdByEmail, blankFields, steps, folderUrl);
                                if (historyId != null)
                                {
                                    newItemId = historyId;
                                    replayed  = true;
                                    itemResult.VersionsCopied = historyCopied;
                                    if (historyIssues != null) createFieldError = historyIssues;
                                }
                                else historyWarning = historyIssues;
                            }
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception historyEx) { historyWarning = historyEx.Message; }
                    }
                    if (!replayed)
                        (newItemId, createFieldError) = await SpService.CreateListItemAsync(
                            TargetUrl.TrimEnd('/'), targetListId,
                            fields, createdDate, modifiedDate,
                            _copyCts.Token, createdByEmail, modifiedByEmail, blankFields, steps, folderUrl);
                    resolvedTargetItemId    = newItemId;
                    itemResult.Status       = CopyStatus.Success;
                    itemResult.ErrorMessage = replayed
                        ? (createFieldError != null ? Loc.T("VM_ItemHistoryPartial", createFieldError) : null)
                        : (createFieldError != null ? Loc.T("VM_FieldWarning", createFieldError) + " " : "")
                          + (historyWarning != null ? Loc.T("VM_ItemHistoryFailed", historyWarning) : "");
                    if (string.IsNullOrEmpty(itemResult.ErrorMessage)) itemResult.ErrorMessage = null;
                }

                if (attachmentProblem != null)
                {
                    itemResult.Status       = CopyStatus.Failed;
                    itemResult.ErrorMessage = string.Join(" ", new[] { itemResult.ErrorMessage, attachmentProblem }.Where(t => !string.IsNullOrEmpty(t)));
                }

                if (CopyPermissions && resolvedTargetItemId != null)
                    await CopyItemPermissionsAsync(resolvedTargetItemId, existing != null && !newFolder);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception itemEx)
            {
                itemResult.Status       = CopyStatus.Failed;
                itemResult.ErrorMessage = itemEx.Message;
                listResult.Status       = CopyStatus.Failed;
            }
        }
    }
}
