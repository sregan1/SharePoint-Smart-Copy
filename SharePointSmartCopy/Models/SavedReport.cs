using SharePointSmartCopy.Localization;
using System.Text.Json.Serialization;

namespace SharePointSmartCopy.Models;

public class SavedReportItem
{
    public string FileName { get; set; } = string.Empty;
    public string SourcePath { get; set; } = string.Empty;
    public string TargetPath { get; set; } = string.Empty;
    // The site pair of a multi-site run this item belongs to (empty otherwise).
    public string SiteLabel { get; set; } = string.Empty;

    [JsonConverter(typeof(JsonStringEnumConverter))]
    public CopyStatus Status { get; set; }

    public int VersionsCopied { get; set; }
    public int VersionsTotal { get; set; }
    public string? ErrorMessage { get; set; }
    public bool IsPermissionResult { get; set; }
    // The pre-copy check refused this item; ErrorMessage holds the reason. Absent in older reports.
    public bool PrecheckFlagged { get; set; }

    [JsonConverter(typeof(JsonStringEnumConverter))]
    public CopyStatus? PermissionStatus { get; set; }
    public string? PermissionDetails { get; set; }

    [JsonConverter(typeof(JsonStringEnumConverter))]
    public CopyStatus? CustomFieldStatus { get; set; }
    public string? CustomFieldDetails { get; set; }

    [JsonIgnore]
    public string StatusDisplay => Status switch
    {
        CopyStatus.Success   => Loc.T("VM_StatusSuccess"),
        CopyStatus.Failed    => Loc.T("VM_StatusFailed"),
        CopyStatus.Skipped   => Loc.T("VM_StatusSkipped"),
        CopyStatus.Cancelled => Loc.T("VM_StatusCancelledBlocked"),
        _                    => Status.ToString()
    };
}

// Root scan scope for a saved run, captured at save time so a "Verify" re-scan can be launched
// later from History — even in a future app session where the live CopyJobs list no longer
// exists. Mirrors VerificationRoot's fields (kept as a separate, plain-data, JSON-serializable
// type rather than reusing VerificationRoot directly, consistent with how SavedReportItem
// mirrors CopyResult rather than being it).
public class SavedReportRoot
{
    public string SourceDriveId { get; set; } = string.Empty;
    public string SourceItemId { get; set; } = string.Empty;
    public string SourceName { get; set; } = string.Empty;
    public bool IsFolder { get; set; }
    public bool IsLibrary { get; set; }
    public bool IsPage { get; set; }
    public string TargetDriveId { get; set; } = string.Empty;
    public string TargetParentItemId { get; set; } = string.Empty;
    public string TargetSubFolderPath { get; set; } = string.Empty;

    // Only in an imported job: "Library/folder" from the site, looked up when the job is opened or run. The ids above are then empty.
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public string? SourcePath { get; set; }
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public string? TargetPath { get; set; }
}

public class SavedReport
{
    public string Id { get; set; } = string.Empty;
    public DateTimeOffset Timestamp { get; set; }
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;
    // The run used "Fix invalid names automatically": Verify compares the source names after the same repair (NameSanitizer).
    public bool AutoFixNames { get; set; }
    // "Fix links to copied content": how many links were pointed at the copy and how many were looked at and left, and the files that changed
    // because of it (Verify does not call them a mismatch). The full list is the links_<id>.csv beside the report.
    public int LinksFixed { get; set; }
    public int LinksLeft { get; set; }
    public bool HasLinkReport { get; set; }
    public List<string> LinkFixedFiles { get; set; } = [];
    public int SuccessCount { get; set; }
    public int FailedCount { get; set; }
    public int SkippedCount { get; set; }
    // Still-Copying items swept up when the run was cancelled or the app closed mid-copy — never
    // actually attempted, so excluded from FailedCount (see CopyStatus.Cancelled).
    public int CancelledCount { get; set; }
    // True for a run recovered from its crash journal (the app closed or crashed before the run finished):
    // the counts cover only the items that had finished, and TotalCount is unknown. See RunJournal.
    public bool Interrupted { get; set; }
    // What stopped the run before its end (empty when it reached it): the counts then cover only what was reached.
    public string RunError { get; set; } = string.Empty;
    // People the target could not find in a cross-tenant run (empty otherwise) — see UnresolvedIdentityLog.
    public List<UnresolvedUser> UnresolvedUsers { get; set; } = [];
    public int TotalCount { get; set; }
    public TimeSpan Duration { get; set; }
    // Sum of CopyResult.SourceSize across the run. 0 for runs where size wasn't known for any row
    // (e.g. Library/Site-scope or permission-only copies) — see MainViewModel.HasKnownTotalSize for
    // the same "don't show a misleading partial sum" reasoning applied to the live progress screens.
    public long TotalSize { get; set; }

    [JsonConverter(typeof(JsonStringEnumConverter))]
    public CopyMode CopyMode { get; set; }

    public List<SavedReportItem> Items { get; set; } = [];

    // A multi-site run: one entry per source/target site pair with its outcome (empty for a single-site run).
    public List<SavedReportSite> Sites { get; set; } = [];

    // Populated from CopyJobs at save time. Empty for reports saved before verification support
    // shipped — that's the signal used to disable the History "Verify" button for old reports.
    public List<SavedReportRoot> Roots { get; set; } = [];

    // Problems met after the copy itself had finished (the folder dates / people / permissions pass).
    public List<string> Notes { get; set; } = [];

    // How often the service asked the copy to slow down during the whole run, and for how long (empty when it never did).
    public string ThrottleSummary { get; set; } = string.Empty;

    [JsonIgnore]
    public string DisplayDate => Timestamp.LocalDateTime.ToString("MMM d, yyyy  h:mm tt");

    [JsonIgnore]
    public string DurationDisplay
    {
        get
        {
            if (Duration.TotalHours >= 1)   return Loc.T("VM_DurationHMS", (int)Duration.TotalHours, Duration.Minutes, Duration.Seconds);
            if (Duration.TotalMinutes >= 1) return Loc.T("VM_DurationMS", (int)Duration.TotalMinutes, Duration.Seconds);
            return Loc.T("VM_DurationS", Duration.Seconds);
        }
    }

    [JsonIgnore]
    public string SizeDisplay => TotalSize > 0 ? SizeFormatter.FormatBytes(TotalSize) : string.Empty;

    [JsonIgnore]
    public string Summary => (RunError.Length > 0 ? Loc.T("VM_SummaryRunError") + "  ·  " : string.Empty) + CountsSummary;

    private string CountsSummary => Interrupted ? Loc.T("VM_SummaryInterrupted", SuccessCount, FailedCount, SkippedCount, CancelledCount, DurationDisplay, SizeSummarySuffix) :
        CancelledCount > 0
        ? Loc.T("VM_SummaryWithCancelled", SuccessCount, FailedCount, SkippedCount, CancelledCount, DurationDisplay, SizeSummarySuffix)
        : Loc.T("VM_Summary", SuccessCount, FailedCount, SkippedCount, DurationDisplay, SizeSummarySuffix);

    private string SizeSummarySuffix => TotalSize > 0 ? $"   ·  {SizeDisplay}" : string.Empty;
}

// Everything the History list needs to show one row, deliberately WITHOUT Items. Deserializing a
// report's JSON into this type instead of SavedReport makes System.Text.Json skip over the (often
// huge) Items array token-by-token rather than materializing a SavedReportItem per file — on a
// tenant with several 100,000+-file runs in its history, decoding all 50 saved reports' full Items
// graphs just to show a one-line summary per run was the dominant cost of opening History. Roots is
// included (cheap — one entry per copy root, not per file) since the Verify button's
// enable/disable check and the verification re-scan itself both only need Roots, not Items. Load a
// specific report's Items lazily via ReportHistoryService.LoadFull only once the user actually
// selects that run or exports/verifies it.
public class SavedReportSummary
{
    public override string ToString() => $"{DisplayDate}: {SourceDisplay} → {TargetDisplay}. {Summary}";   // what a screen reader calls the row
    public string Id { get; set; } = string.Empty;
    public DateTimeOffset Timestamp { get; set; }
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;
    public int SuccessCount { get; set; }
    public int FailedCount { get; set; }
    public int SkippedCount { get; set; }
    public int CancelledCount { get; set; }
    // True for a run recovered from its crash journal (the app closed or crashed before the run finished):
    // the counts cover only the items that had finished, and TotalCount is unknown. See RunJournal.
    public bool Interrupted { get; set; }
    // What stopped the run before its end (empty when it reached it): the counts then cover only what was reached.
    public string RunError { get; set; } = string.Empty;
    // People the target could not find in a cross-tenant run (empty otherwise) — see UnresolvedIdentityLog.
    public List<UnresolvedUser> UnresolvedUsers { get; set; } = [];
    public int TotalCount { get; set; }
    public TimeSpan Duration { get; set; }
    public long TotalSize { get; set; }

    [JsonConverter(typeof(JsonStringEnumConverter))]
    public CopyMode CopyMode { get; set; }

    // The run repaired invalid names, so Verify compares the source names after the same repair.
    public int LinksFixed { get; set; }
    public int LinksLeft { get; set; }
    public bool HasLinkReport { get; set; }
    public List<string> LinkFixedFiles { get; set; } = [];
    public bool AutoFixNames { get; set; }
    public List<SavedReportRoot> Roots { get; set; } = [];

    // Problems met after the copy itself had finished (the folder dates / people / permissions pass).
    public List<string> Notes { get; set; } = [];

    // How often the service asked the copy to slow down during the whole run, and for how long (empty when it never did).
    public string ThrottleSummary { get; set; } = string.Empty;

    // A multi-site run: one entry per site pair with its outcome (empty for any other run).
    public List<SavedReportSite> Sites { get; set; } = [];

    // What the History list shows for the source and the target: the address for an ordinary run, "3 sites: A, B, C" for a multi-site
    // one (the Source/Target URLs themselves stay real addresses, as the report file name and Verify use them).
    [JsonIgnore]
    public string SourceDisplay => Sites.Count > 1 ? SiteList(Sites.Select(x => x.Label)) : SiteUrlHelperShort(SourceUrl);
    [JsonIgnore]
    public string TargetDisplay => Sites.Count > 1 ? SiteList(Sites.Select(x => SiteUrlHelperShort(x.TargetUrl))) : SiteUrlHelperShort(TargetUrl);
    // One line per site: its name, how it ended and its counts.
    [JsonIgnore]
    public string SitesDetail => string.Join("\n", Sites.Select(x => $"{x.Label}: {x.Status}{(string.IsNullOrEmpty(x.Summary) ? "" : " (" + x.Summary + ")")}"));
    [JsonIgnore]
    public bool IsMultiSite => Sites.Count > 1;
    [JsonIgnore]
    public bool HasNotes => Notes.Count > 0;
    [JsonIgnore]
    public string NotesText => Notes.Count == 0 ? string.Empty
        : Loc.T("VM_ReportNotesLine", Notes.Count, Notes[0].Length > 140 ? Notes[0][..140] + "..." : Notes[0]);

    private static string SiteList(IEnumerable<string> names)
    {
        var l = names.ToList();
        return Loc.T("VM_SitesListSummary", l.Count, string.Join(", ", l.Take(3)) + (l.Count > 3 ? "..." : ""));
    }
    private static string SiteUrlHelperShort(string url)
        => Uri.TryCreate(url, UriKind.Absolute, out var u) ? (u.AbsolutePath.Trim('/') is { Length: > 0 } p ? p : u.Host) : url;


    [JsonIgnore]
    public string DisplayDate => Timestamp.LocalDateTime.ToString("MMM d, yyyy  h:mm tt");

    [JsonIgnore]
    public string DurationDisplay
    {
        get
        {
            if (Duration.TotalHours >= 1)   return Loc.T("VM_DurationHMS", (int)Duration.TotalHours, Duration.Minutes, Duration.Seconds);
            if (Duration.TotalMinutes >= 1) return Loc.T("VM_DurationMS", (int)Duration.TotalMinutes, Duration.Seconds);
            return Loc.T("VM_DurationS", Duration.Seconds);
        }
    }

    [JsonIgnore]
    public string SizeDisplay => TotalSize > 0 ? SizeFormatter.FormatBytes(TotalSize) : string.Empty;

    [JsonIgnore]
    public string Summary => (RunError.Length > 0 ? Loc.T("VM_SummaryRunError") + "  ·  " : string.Empty) + CountsSummary;

    private string CountsSummary => Interrupted ? Loc.T("VM_SummaryInterrupted", SuccessCount, FailedCount, SkippedCount, CancelledCount, DurationDisplay, SizeSummarySuffix) :
        CancelledCount > 0
        ? Loc.T("VM_SummaryWithCancelled", SuccessCount, FailedCount, SkippedCount, CancelledCount, DurationDisplay, SizeSummarySuffix)
        : Loc.T("VM_Summary", SuccessCount, FailedCount, SkippedCount, DurationDisplay, SizeSummarySuffix);

    private string SizeSummarySuffix => TotalSize > 0 ? $"   ·  {SizeDisplay}" : string.Empty;
}

public class SavedReportSite
{
    public string Label { get; set; } = string.Empty;
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;
    public string Status { get; set; } = string.Empty;
    public string Summary { get; set; } = string.Empty;
}
