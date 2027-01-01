using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.ViewModels;

// Partial class MainViewModel: the host of a site/library run (SiteRunService). The options and results it asks for are the view model's own;
// they are exposed through the interface explicitly so nothing else sees them.
public partial class MainViewModel : ISiteRunHost
{
    private string _currentSiteLabel = string.Empty;
    private Func<IProgress<bool>?>? _makeMetadataProgress;

    bool ISiteRunHost.IsSiteScope => IsSiteScope;
    bool ISiteRunHost.CopyPermissions => CopyPermissions;
    bool ISiteRunHost.CopyLibraryContent => CopyLibraryContent;
    bool ISiteRunHost.CopyVersions => CopyVersions;
    bool ISiteRunHost.CopyAllVersions => CopyAllVersions;
    int ISiteRunHost.MaxVersions => MaxVersions;
    int ISiteRunHost.ListItemVersionLimit => ListItemVersionLimit;
    CopyMode ISiteRunHost.CopyMode => CopyMode;
    OverwriteMode ISiteRunHost.OverwriteMode => OverwriteMode;
    int ISiteRunHost.MaxParallelCopies => MaxParallelCopies;
    bool ISiteRunHost.EffectiveCopyCustomColumns => EffectiveCopyCustomColumns;
    bool ISiteRunHost.CopyCustomColumns => CopyCustomColumns;
    bool ISiteRunHost.CopySiteDefinitions => CopySiteDefinitions;
    bool ISiteRunHost.CopyLookupDependencies => CopyLookupDependencies;
    bool ISiteRunHost.RemapPageWebPartUrls => RemapPageWebPartUrls;
    bool ISiteRunHost.PreserveMetadata => PreserveMetadata;
    bool ISiteRunHost.AutoFixNames => AutoFixNames;
    bool ISiteRunHost.CopySiteGroupMembers => CopySiteGroupMembers;
    bool ISiteRunHost.MatchSourcePermissions => MatchSourcePermissions;
    bool ISiteRunHost.CopySiteAppearance => CopySiteAppearance;
    CopyFilter? ISiteRunHost.Filter => BuildCopyFilter();
    bool ISiteRunHost.ReapplyFolderMetadataEveryRun => ReapplyFolderMetadataEveryRun;
    bool ISiteRunHost.UpdateExistingStructure => UpdateExistingStructure;
    ObservableCollection<ColumnMapping> ISiteRunHost.ColumnMappings => ColumnMappings;
    IReadOnlyList<ListMappingContext> ISiteRunHost.ListMappingContexts => ListMappingContexts;
    IEnumerable<SharePointNode> ISiteRunHost.SourceLibraries => SourceLibraries;

    ObservableCollection<CopyResult> ISiteRunHost.CopyResults => CopyResults;
    string ISiteRunHost.StatusMessage { set => StatusMessage = value; }
    void ISiteRunHost.PushActivity(string message) => PushActivity(message);
    IProgress<bool>? ISiteRunHost.MakeMetadataProgress() => _makeMetadataProgress?.Invoke();
    void ISiteRunHost.AddPermissionResult(PermissionCopyResult perm, string targetPath, CopyResult? targetRow) => AddPermissionResult(perm, targetPath, targetRow);
    void ISiteRunHost.AddColumnCreationResult(string listTitle, string targetPath, (List<string> Created, List<string> Failed) result) => AddColumnCreationResult(listTitle, targetPath, result);
    void ISiteRunHost.ReportBulkReadFailure(string siteUrl, Exception ex) => ReportBulkReadFailure(siteUrl, ex);

    // The pair loop's bookkeeping: which site is being copied (rows get its label), and how each ended.
    void ISiteRunHost.BeginPair(SitePair pair, int index, int count)
    {
        SelectRunPair(pair);
        _currentSiteLabel = pair.Label;
        pair.RunStatus    = Loc.T("VM_SiteRunCopying");
        PushActivity(Loc.T("VM_SiteRunStart", index + 1, count, pair.Label));
    }
    void ISiteRunHost.PairDone(SitePair pair) { pair.RunStatus = Loc.T("VM_SiteRunDone"); pair.Summary = SummarizePair(pair); }
    void ISiteRunHost.PairCanceled(SitePair pair) => pair.RunStatus = Loc.T("VM_SiteRunCancelled");
    void ISiteRunHost.PairFailed(SitePair pair, Exception ex)
    {
        pair.RunStatus = Loc.T("VM_SiteRunFailed");
        PushActivity(Loc.T("VM_SiteRunFailedActivity", pair.Label, ex.Message));
    }
}
