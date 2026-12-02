using CommunityToolkit.Mvvm.ComponentModel;

namespace SharePointSmartCopy.Models;

// One source site and the existing target site it is copied into, for a Site-scope run. A single-site copy is a list of one.
public partial class SitePair : ObservableObject
{
    [ObservableProperty] private string _sourceUrl = string.Empty;
    [ObservableProperty] private string _sourceSiteId = string.Empty;
    [ObservableProperty] private string _sourceTitle = string.Empty;

    [ObservableProperty] private string _targetUrl = string.Empty;
    [ObservableProperty] private string _targetSiteId = string.Empty;

    // Empty = not checked yet; otherwise a short message ("OK" text is empty, an error says why the target cannot be used).
    [ObservableProperty] private string _targetProblem = string.Empty;
    [ObservableProperty] private bool _targetResolved;
    // The target was looked up and does not exist: the row offers "Create" (SiteProvisioningService).
    [ObservableProperty] private bool _canCreateTarget;
    [ObservableProperty] private bool _isCreatingTarget;

    // The user typed this row's target (so a later suggestion must not overwrite it).
    [ObservableProperty] private bool _isTargetEdited;
    // The connected source site: its target is the connected target site, not editable here.
    [ObservableProperty] private bool _isConnectedPair;

    // Site scope: null = the whole site; otherwise only these libraries, whole or limited to chosen folders and files.
    public ContentSelection? Selection { get; set; }

    // Outcome while and after a run (shown per site in the results).
    [ObservableProperty] private string _runStatus = string.Empty;
    [ObservableProperty] private string _summary = string.Empty;

    // What rows and reports call this pair: the source site's title, else its URL path.
    // Two sites can share a title ("Team Site"); the picker then sets LabelOverride so rows, filters and summaries never mix them up.
    [ObservableProperty] private string _labelOverride = string.Empty;
    public string Label => !string.IsNullOrEmpty(LabelOverride) ? LabelOverride
                         : !string.IsNullOrWhiteSpace(SourceTitle) ? SourceTitle : ShortUrl(SourceUrl);
    public string TitleOnly => !string.IsNullOrWhiteSpace(SourceTitle) ? SourceTitle : ShortUrl(SourceUrl);

    public static string ShortUrl(string url)
        => Uri.TryCreate(url?.Trim(), UriKind.Absolute, out var u) ? u.AbsolutePath.Trim('/') is { Length: > 0 } p ? p : u.Host : url ?? string.Empty;

    partial void OnSourceTitleChanged(string value) { OnPropertyChanged(nameof(Label)); OnPropertyChanged(nameof(TitleOnly)); }
    partial void OnLabelOverrideChanged(string value) => OnPropertyChanged(nameof(Label));
    partial void OnSourceUrlChanged(string value) => OnPropertyChanged(nameof(Label));
}
