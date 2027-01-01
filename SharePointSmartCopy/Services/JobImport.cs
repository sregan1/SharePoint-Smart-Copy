using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.ViewModels;

namespace SharePointSmartCopy.Services;

// Saved jobs as a JSON array with the key names of the app's own job files. Written by hand, each root names a SourcePath and a TargetPath
// instead of drive and item ids; written by Export, the jobs are complete. Reading it needs no sign-in: what a job names is looked up when it is opened or run.
public static class JobImport
{
    public sealed record Result(IReadOnlyList<SavedJob> Jobs, IReadOnlyList<(string Name, string Why)> Skipped);

    // The jobs as a file Parse reads. What belongs to this PC and account stays out: earlier runs and the webhook address (encrypted for this account).
    public static string Export(IEnumerable<SavedJob> jobs)
    {
        var all = new JsonArray();
        foreach (var job in jobs)
        {
            var node = (JsonObject)JsonSerializer.SerializeToNode(job, SavedJobStore.Json)!;
            foreach (var key in (string[])[nameof(SavedJob.LastRun), nameof(SavedJob.LastResult), nameof(SavedJob.LastOutcome), nameof(SavedJob.CertificateNotices),
                                           nameof(SavedJob.Created), nameof(SavedJob.ProtectedNotifyWebhook)]) node.Remove(key);
            all.Add(node);
        }
        return all.ToJsonString(SavedJobStore.Json);
    }

    // window: the settings the window has now. Only its app registrations and people mapping are used; every other option an entry leaves out
    // gets the app's default. Throws JsonException when the text is not an array of jobs. An entry that cannot be imported never stops the others.
    public static Result Parse(string json, SavedJobSettings window)
    {
        // a misspelled key is refused rather than quietly replaced by the default, and so is a number where a choice has a name
        var options = new JsonSerializerOptions(SavedJobStore.Json) { PropertyNameCaseInsensitive = true, UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow };
        options.Converters.Clear();
        options.Converters.Add(new JsonStringEnumConverter(allowIntegerValues: false));
        using var document = JsonDocument.Parse(json, new JsonDocumentOptions { AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip });
        if (document.RootElement.ValueKind != JsonValueKind.Array) throw new JsonException(Loc.T("Job_ImportNotArray"));

        var jobs = new List<SavedJob>();
        var skipped = new List<(string, string)>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var number = 0;
        foreach (var entry in document.RootElement.EnumerateArray())
        {
            number++;
            var label = Find(entry, "Name") is { ValueKind: JsonValueKind.String } n && n.GetString() is { Length: > 0 } text ? text : Loc.T("Job_ImportEntry", number);
            if (HasNull(entry)) { skipped.Add((label, Loc.T("Job_ImportNull"))); continue; }

            SavedJob? job;
            try { job = entry.ValueKind == JsonValueKind.Object ? WithDefaults(entry).Deserialize<SavedJob>(options) : entry.Deserialize<SavedJob>(options); }
            catch (JsonException ex) { skipped.Add((label, ex.Message.Split(" | LineNumber")[0])); continue; }   // the line is one of the entry with its defaults, not of the file

            if (job == null || string.IsNullOrWhiteSpace(job.Name)) { skipped.Add((label, Loc.T("Job_ImportNoName"))); continue; }
            job.Name = job.Name.Trim();
            if ((Problem(job) ?? ApplyConnection(job, Find(entry, "Settings"), window)) is { } why) { skipped.Add((job.Name, why)); continue; }
            if (!names.Add(SavedJobStore.FileSafe(job.Name))) { skipped.Add((job.Name, Loc.T("Job_ImportDuplicate"))); continue; }

            job.SourceUrl = job.SourceUrl.Trim().TrimEnd('/');
            job.TargetUrl = job.TargetUrl.Trim().TrimEnd('/');
            job.LastRun = null;
            job.LastResult = string.Empty;
            job.LastOutcome = null;
            job.CertificateNotices = [];
            jobs.Add(job);
        }
        return new Result(jobs, skipped);
    }

    // The entry laid over a job with the app's defaults. SavedJob's own initial values are not those: old job files rely on them.
    private static JsonObject WithDefaults(JsonElement entry)
    {
        var app = new AppSettings();
        var job = (JsonObject)JsonSerializer.SerializeToNode(new SavedJob
        {
            CopyMode             = app.PreferredCopyMode,
            OverwriteMode        = app.OverwriteMode ?? OverwriteMode.Skip,
            CopyVersions         = app.CopyVersions,
            CopyAllVersions      = app.CopyAllVersions,
            MaxVersions          = app.MaxVersions,
            MaxParallelCopies    = app.MaxParallelCopies,
            PreserveMetadata     = app.PreserveMetadata,
            CopyPermissions      = app.CopyPermissions,
            CopyCustomColumns    = app.CopyCustomColumns,
            AutoFixNames         = app.AutoFixNames,
            FixLinks             = app.FixLinks,
            CopySiteGroupMembers = app.CopySiteGroupMembers,
            MatchSourcePermissions = app.MatchSourcePermissions,
            CopySiteAppearance   = app.CopySiteAppearance,
            IncrementalChanges   = app.IncrementalChanges,
            KeepVersionLabels    = app.KeepVersionLabels,
            Settings = new SavedJobSettings
            {
                ReapplyFolderMetadataEveryRun = app.ReapplyFolderMetadataEveryRun,
                CopyLibraryContent            = app.CopyLibraryContent,
                RemapPageWebPartUrls          = app.RemapPageWebPartUrls,
                CopyNavigation                = app.CopyNavigation,
                CopyLookupDependencies        = app.CopyLookupDependencies,
                CopyTermSets                  = app.CopyTermSets,
                CopyViews                     = app.CopyViews,
                CopyListSettings              = app.CopyListSettings,
                CopyContentTypes              = app.CopyContentTypes,
                CopyColumnRules               = app.CopyColumnRules,
                CopyTemplates                 = app.CopyTemplates,
                UpdateExistingStructure       = app.UpdateExistingStructure,
                CopySiteDefinitions           = app.CopySiteDefinitions,
                CopySiteSettings              = app.CopySiteSettings,
            },
        }, SavedJobStore.Json)!;
        Lay(job, entry);
        return job;

        static void Lay(JsonObject onto, JsonElement from)
        {
            foreach (var p in from.EnumerateObject())
            {
                var key = onto.Select(k => k.Key).FirstOrDefault(k => k.Equals(p.Name, StringComparison.OrdinalIgnoreCase)) ?? p.Name;
                if (key == nameof(SavedJob.Settings) && p.Value.ValueKind == JsonValueKind.Object && onto[key] is JsonObject inner) Lay(inner, p.Value);
                else onto[key] = JsonSerializer.SerializeToNode(p.Value);
            }
        }
    }

    // Which sign-ins the job uses, for what the entry does not say itself. The connection mode follows from the two addresses, not from the window.
    // Returns why the job cannot be imported, or null.
    private static string? ApplyConnection(SavedJob job, JsonElement? given, SavedJobSettings window)
    {
        var settings = job.Settings!;
        var windowIsMulti = window.ConnectionMode == ConnectionMode.MultiTenant;
        var namesSource = settings.SourceRegistration != null;
        if (Find(given, nameof(SavedJobSettings.ConnectionMode)) == null)
        {
            var twoTenants = !MainViewModel.TenantOf(job.SourceUrl).Equals(MainViewModel.TenantOf(job.TargetUrl), StringComparison.OrdinalIgnoreCase);
            if (twoTenants && !windowIsMulti && settings.TargetRegistration == null) return Loc.T("Job_ImportTwoTenants");
            settings.ConnectionMode = twoTenants ? ConnectionMode.MultiTenant : ConnectionMode.SingleTenant;
        }
        settings.SourceRegistration ??= window.SourceRegistration;
        if (settings.ConnectionMode != ConnectionMode.MultiTenant) return null;
        if (!namesSource) settings.TargetRegistration ??= window.TargetRegistration;   // an entry that names only the source uses it for both sides
        if (windowIsMulti && Find(given, nameof(SavedJobSettings.IdentityMapping)) == null) settings.IdentityMapping = window.IdentityMapping;
        return null;
    }

    private static string? Problem(SavedJob job)
    {
        // A library or a site is not named by a path a person could write: such a job comes from Export.
        if (job.Scope == CopyScope.Library ? job.Libraries.Count == 0 || job.Libraries.Any(l => l.DriveId.Length == 0 && l.ListId.Length == 0)
            : job.Scope == CopyScope.Site ? job.SitePairs.Count == 0
            : job.Scope != CopyScope.Files) return Loc.T("Job_ImportScope");
        if (!IsSite(job.SourceUrl) || !IsSite(job.TargetUrl) || job.SitePairs.Any(p => !IsSite(p.Source) || !IsSite(p.Target))) return Loc.T("Job_ImportBadUrl");
        if (job.Scope == CopyScope.Files && (job.Roots.Count == 0 || !job.Roots.All(HasPlace))) return Loc.T("Job_ImportNoPaths");
        if (job.MaxParallelCopies is < 1 or > 16) return Loc.T("Job_ImportBadNumber", nameof(SavedJob.MaxParallelCopies), 1, 16);
        if (!job.CopyAllVersions && job.MaxVersions is < 1 or > 50000) return Loc.T("Job_ImportBadNumber", nameof(SavedJob.MaxVersions), 1, 50000);
        if (job.NotifyWebhookUrl.Length > 0 && !(Uri.TryCreate(job.NotifyWebhookUrl.Trim(), UriKind.Absolute, out var hook) && hook.Scheme == Uri.UriSchemeHttps)) return Loc.T("Ui_SaveJobBadWebhook");
        var typed = MainViewModel.FilterProblemOf(job.FilterModifiedAfter, job.FilterModifiedBefore, job.FilterMinSizeMb, job.FilterMaxSizeMb);
        if (typed.Length == 0) typed = MainViewModel.RunControlsProblemOf(job.SpeedLimitMb, job.WindowFrom, job.WindowTo);
        return typed.Length > 0 ? typed : null;
    }

    // By its paths, or by ids as in a job the app saved.
    private static bool HasPlace(SavedReportRoot r) => r.SourcePath != null || r.TargetPath != null
        ? !string.IsNullOrWhiteSpace(r.SourcePath) && !string.IsNullOrWhiteSpace(r.TargetPath)
        : r.SourceDriveId.Length > 0 && r.SourceItemId.Length > 0 && r.TargetDriveId.Length > 0 && r.TargetParentItemId.Length > 0;

    // An address copied from the browser is often that of a page or a view, or a sharing link ("/:f:/s/Team/...").
    private static bool IsSite(string url) =>
        Uri.TryCreate(url.Trim(), UriKind.Absolute, out var u) && u.Scheme == Uri.UriSchemeHttps && u.Query.Length == 0 && u.Fragment.Length == 0
        && !u.AbsolutePath.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase) && !u.AbsolutePath.Contains("/_layouts/", StringComparison.OrdinalIgnoreCase)
        && !u.AbsolutePath.StartsWith("/:", StringComparison.Ordinal);

    private static JsonElement? Find(JsonElement? of, string name)
    {
        if (of is not { ValueKind: JsonValueKind.Object } o) return null;
        JsonElement? found = null;
        foreach (var p in o.EnumerateObject()) if (p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) found = p.Value;   // the last one, as when it is read
        return found;
    }

    private static bool HasNull(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.Null   => true,
        JsonValueKind.Object => e.EnumerateObject().Any(p => p.Name.Equals(nameof(SavedJobPair.Content), StringComparison.OrdinalIgnoreCase) && p.Value.ValueKind == JsonValueKind.Object
            ? p.Value.EnumerateObject().Any(l => l.Value.ValueKind != JsonValueKind.Null && HasNull(l.Value))   // null there is a whole library
            : HasNull(p.Value)),
        JsonValueKind.Array  => e.EnumerateArray().Any(HasNull),
        _                    => false,
    };
}
