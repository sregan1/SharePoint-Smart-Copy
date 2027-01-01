using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Serialization;

namespace SharePointSmartCopy.Models;

// A copy the user set up once and can run again, from the app or unattended from the command line (SharePointSmartCopy.exe --run-job "name").
// It holds what the wizard held at the Options step: where from and to, what is selected (Files scope: the saved roots; Library scope: the
// libraries and lists; Site scope: the site pairs), and the options. Filters are kept as the text the user typed. Stored one file per job in %APPDATA%\SharePointSmartCopy\jobs.
public class SavedJob
{
    public string Name { get; set; } = string.Empty;
    public DateTimeOffset Created { get; set; } = DateTimeOffset.Now;

    public CopyScope Scope { get; set; } = CopyScope.Files;
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;

    // Files scope: the folders, files and libraries selected (same record a History entry keeps for Resume and Verify).
    public List<SavedReportRoot> Roots { get; set; } = [];
    // Library scope: the libraries and lists chosen in the tree. One added at the source later is not part of the job.
    public List<SavedJobLibrary> Libraries { get; set; } = [];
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
    public bool MatchSourcePermissions { get; set; }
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

    // The rest of what decides how the job runs. Null in a job saved by an earlier version: it runs with the window's current settings.
    public SavedJobSettings? Settings { get; set; }

    // Every side of the job signs in with a certificate, so it can run with nobody signed in to Windows.
    public bool UsesOnlyCertificates(AppSettings settings)
    {
        AzureRegistration? Of(SavedJobRegistration? r) => r != null && settings.IndexOfRegistration(r) is >= 0 and var i ? settings.Registrations[i] : null;
        var multi  = (Settings?.ConnectionMode ?? settings.ConnectionMode) == ConnectionMode.MultiTenant;
        var source = Settings == null ? settings.ActiveRegistration : Of(Settings.SourceRegistration);
        var target = !multi ? source : Settings == null ? settings.TargetRegistration : Settings.TargetRegistration == null ? source : Of(Settings.TargetRegistration);
        return !string.IsNullOrWhiteSpace(source?.CertificateThumbprint) && !string.IsNullOrWhiteSpace(target?.CertificateThumbprint);
    }

    // Run controls: a speed limit in MB/s (empty = none) and a daily window the run copies in ("20:00" to "06:00", empty = any time).
    public string SpeedLimitMb { get; set; } = string.Empty;
    public string WindowFrom { get; set; } = string.Empty;
    public string WindowTo { get; set; } = string.Empty;

    // Told when an unattended run finishes: a Microsoft Teams (or Slack-compatible) incoming-webhook address and/or an email address
    // (sent from the signed-in account with Microsoft Graph, which needs the optional Mail.Send permission).
    // The webhook address lets anyone post to the channel, so the file holds it encrypted for this Windows account (DPAPI).
    [JsonIgnore] public string NotifyWebhookUrl
    {
        get => _webhook;
        set { _webhook = value ?? string.Empty; _unreadableWebhook = null; }
    }
    private string _webhook = string.Empty;
    private string? _unreadableWebhook;
    // The file came from another PC or Windows account: the address is there but cannot be read here. Kept as it is until a new one is entered.
    [JsonIgnore] public bool IsWebhookUnreadable => _unreadableWebhook != null;

    public string? ProtectedNotifyWebhook
    {
        get => _unreadableWebhook ?? (_webhook.Length == 0 ? null
            : Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(_webhook), null, DataProtectionScope.CurrentUser)));
        set
        {
            if (string.IsNullOrEmpty(value)) return;
            try { _webhook = Encoding.UTF8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(value), null, DataProtectionScope.CurrentUser)); }
            catch (Exception ex) when (ex is CryptographicException or FormatException) { _unreadableWebhook = value; }
        }
    }

    // Earlier versions wrote the address as text: still read, never written (the next save encrypts it).
    [JsonPropertyName("NotifyWebhookUrl")] public string? PlainNotifyWebhookUrl
    {
        get => null;
        set { if (!string.IsNullOrEmpty(value)) _webhook = value; }
    }
    public string NotifyEmail { get; set; } = string.Empty;

    // This job replaces an earlier one of the same name. When it names nobody to tell, the people the earlier one told are still told.
    public void KeepNotificationsOf(SavedJob earlier)
    {
        if (NotifyWebhookUrl.Length > 0 || IsWebhookUnreadable || NotifyEmail.Length > 0) return;
        (_webhook, _unreadableWebhook) = (earlier._webhook, earlier._unreadableWebhook);
        (NotifyEmail, NotifyOnlyOnProblems, NotifyWithDetails) = (earlier.NotifyEmail, earlier.NotifyOnlyOnProblems, earlier.NotifyWithDetails);
        CertificateNotices = new(earlier.CertificateNotices);
    }

    public bool NotifyOnlyOnProblems { get; set; }
    // Name the items that failed in the message and attach the report to an email. Off unless asked for: file names then leave this PC.
    public bool NotifyWithDetails { get; set; }
    // How close to its expiry each certificate was at the last notification about it (see CertificateCheck.Expiring.Step), so each step is told once.
    public Dictionary<string, int> CertificateNotices { get; set; } = [];

    // The last unattended or in-app run of this job, for the list.
    public DateTimeOffset? LastRun { get; set; }
    public string LastResult { get; set; } = string.Empty;
    // "Clean", "Problems" or "NotRun": the color of the line above. Null in a job last run by an earlier version.
    public string? LastOutcome { get; set; }
}

// Which app registration a job signs in with. Identifiers only: the certificate or client secret stays in Settings.
public class SavedJobRegistration
{
    public string Name { get; set; } = string.Empty;
    public string ClientId { get; set; } = string.Empty;
    public string TenantId { get; set; } = string.Empty;
}

// An option added here later must be nullable, so a job saved before it existed keeps using the current setting.
public class SavedJobSettings
{
    public ConnectionMode ConnectionMode { get; set; }
    public SavedJobRegistration? SourceRegistration { get; set; }
    public SavedJobRegistration? TargetRegistration { get; set; }   // null = the same as the source
    public IdentityMappingSettings IdentityMapping { get; set; } = new();
    public List<ColumnMapping> ColumnMappings { get; set; } = [];

    public bool ReapplyFolderMetadataEveryRun { get; set; }
    public bool CopyLibraryContent { get; set; }
    public bool RemapPageWebPartUrls { get; set; }
    public bool CopyNavigation { get; set; }
    public bool CopyLookupDependencies { get; set; }
    public bool CopyTermSets { get; set; }
    public bool CopyViews { get; set; }
    public bool CopyListSettings { get; set; }
    public bool CopyContentTypes { get; set; }
    public bool CopyColumnRules { get; set; }
    public bool CopyTemplates { get; set; }
    public bool UpdateExistingStructure { get; set; }
    public bool CopySiteDefinitions { get; set; }
    public bool CopySiteSettings { get; set; }
}

// One library or list of a Library-scope job. Found again by its id, so renaming it at the source does not matter.
public class SavedJobLibrary
{
    public string Title { get; set; } = string.Empty;
    public string DriveId { get; set; } = string.Empty;   // a library
    public string ListId { get; set; } = string.Empty;    // a list
    public string? TargetName { get; set; }

    // A list whose items go into a list chosen on the Target step, instead of being copied as a whole.
    public bool ItemsOnly { get; set; }
    public List<string>? ItemIds { get; set; }            // null = every item, also ones added later
    public string? DestinationListId { get; set; }        // null = a new list named DestinationName
    public string DestinationName { get; set; } = string.Empty;
    public List<ColumnMapping> ColumnMappings { get; set; } = [];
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
