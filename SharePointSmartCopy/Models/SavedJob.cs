namespace SharePointSmartCopy.Models;

// A copy the user set up once and can run again, from the app or unattended from the command line (SharePointSmartCopy.exe --run-job "name").
// It holds what the wizard held at the Options step: where from and to, what is selected (Files scope: the saved roots; Site scope: the site
// pairs), and the options. Filters are kept as the text the user typed. Stored one file per job in %APPDATA%\SharePointSmartCopy\jobs.
public class SavedJob
{
    public string Name { get; set; } = string.Empty;
    public DateTimeOffset Created { get; set; } = DateTimeOffset.Now;

    public CopyScope Scope { get; set; } = CopyScope.Files;
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;

    // Files scope: the folders, files and libraries selected (same record a History entry keeps for Resume and Verify).
    public List<SavedReportRoot> Roots { get; set; } = [];
    // Site scope: every source site and the target site it is copied into.
    public List<SavedJobPair> SitePairs { get; set; } = [];

    // options
    public CopyMode CopyMode { get; set; } = CopyMode.MigrationApi;
    public OverwriteMode OverwriteMode { get; set; } = OverwriteMode.Skip;
    public bool CopyVersions { get; set; } = true;
    public bool CopyAllVersions { get; set; } = true;
    public int MaxVersions { get; set; }
    public int MaxParallelCopies { get; set; } = 4;
    public bool PreserveMetadata { get; set; } = true;
    public bool CopyPermissions { get; set; }
    public bool CopyCustomColumns { get; set; }
    public bool AutoFixNames { get; set; }
    public bool FixLinks { get; set; }
    public bool CopySiteGroupMembers { get; set; }
    public bool CopySiteAppearance { get; set; }
    public bool IncrementalChanges { get; set; }
    public bool KeepVersionLabels { get; set; }
    public string FilterModifiedAfter { get; set; } = string.Empty;
    public string FilterModifiedBefore { get; set; } = string.Empty;
    public string FilterIncludeExtensions { get; set; } = string.Empty;
    public string FilterExcludeExtensions { get; set; } = string.Empty;
    public string FilterMinSizeMb { get; set; } = string.Empty;
    public string FilterMaxSizeMb { get; set; } = string.Empty;
    public string FilterCreatedBy { get; set; } = string.Empty;

    // Run controls: a speed limit in MB/s (empty = none) and a daily window the run copies in ("20:00" to "06:00", empty = any time).
    public string SpeedLimitMb { get; set; } = string.Empty;
    public string WindowFrom { get; set; } = string.Empty;
    public string WindowTo { get; set; } = string.Empty;

    // Told when an unattended run finishes: a Microsoft Teams (or Slack-compatible) incoming-webhook address and/or an email address
    // (sent from the signed-in account with Microsoft Graph, which needs the optional Mail.Send permission).
    public string NotifyWebhookUrl { get; set; } = string.Empty;
    public string NotifyEmail { get; set; } = string.Empty;
    public bool NotifyOnlyOnProblems { get; set; }

    // The last unattended or in-app run of this job, for the list.
    public DateTimeOffset? LastRun { get; set; }
    public string LastResult { get; set; } = string.Empty;
}

public class SavedJobPair
{
    public string Source { get; set; } = string.Empty;
    public string Target { get; set; } = string.Empty;
    // Site scope: null = the whole site; otherwise library title -> null (whole library) or the folders and files chosen in it.
    public Dictionary<string, List<string>?>? Content { get; set; }
    // Site scope: the custom lists chosen (null = every list). Only meaningful with Content.
    public List<string>? ContentLists { get; set; }
}
