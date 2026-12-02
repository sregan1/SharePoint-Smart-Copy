using System.IO;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Models;

// "Only copy files that match": the rules a file must meet to be copied. Every rule that is set must match (they are ANDed); a rule left empty
// is not applied; a value the scan did not report (a size or date that is unknown) never excludes a file. Folders are not filtered, but a
// folder that no matching file lands in is not created (a folder that is empty at the source still is).
public sealed record CopyFilter(
    DateTimeOffset? ModifiedAfter = null,
    DateTimeOffset? ModifiedBefore = null,
    IReadOnlyList<string>? IncludeExtensions = null,
    IReadOnlyList<string>? ExcludeExtensions = null,
    long? MinSizeBytes = null,
    long? MaxSizeBytes = null,
    string? CreatedBy = null)
{
    public bool IsEmpty =>
        ModifiedAfter == null && ModifiedBefore == null && IncludeExtensions is not { Count: > 0 } && ExcludeExtensions is not { Count: > 0 }
        && MinSizeBytes == null && MaxSizeBytes == null && string.IsNullOrWhiteSpace(CreatedBy);

    // Splits "docx, .xlsx; pdf" into normalized extensions ("docx", "xlsx", "pdf"; lowercase, no dot).
    public static IReadOnlyList<string> ParseExtensions(string? text) =>
        (text ?? string.Empty).Split([',', ';', ' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
            .Select(e => e.Trim().TrimStart('*').TrimStart('.').ToLowerInvariant())
            .Where(e => e.Length > 0).Distinct().ToList();

    // The reason a file does NOT match (shown in the log), or null when it matches and is copied.
    public string? ExcludeReason(string fileName, DateTimeOffset? modified, long? size, string? createdByEmail)
    {
        var ext = Path.GetExtension(fileName).TrimStart('.').ToLowerInvariant();
        if (IncludeExtensions is { Count: > 0 } && !IncludeExtensions.Contains(ext)) return Loc.T("Flt_NotIncluded", ext.Length > 0 ? "." + ext : Loc.T("Flt_NoExtension"));
        if (ExcludeExtensions is { Count: > 0 } && ExcludeExtensions.Contains(ext)) return Loc.T("Flt_Excluded", "." + ext);
        if (ModifiedAfter is { } after && modified is { } m1 && m1 < after) return Loc.T("Flt_TooOld", m1.ToString("d"), after.ToString("d"));
        if (ModifiedBefore is { } before && modified is { } m2 && m2 >= before) return Loc.T("Flt_TooNew", m2.ToString("d"), before.ToString("d"));
        if (MinSizeBytes is { } min && size is { } s1 && s1 < min) return Loc.T("Flt_TooSmall", SizeFormatter.FormatBytes(s1), SizeFormatter.FormatBytes(min));
        if (MaxSizeBytes is { } max && size is { } s2 && s2 > max) return Loc.T("Flt_TooBig", SizeFormatter.FormatBytes(s2), SizeFormatter.FormatBytes(max));
        if (!string.IsNullOrWhiteSpace(CreatedBy) && !string.IsNullOrEmpty(createdByEmail)
            && !createdByEmail.Contains(CreatedBy.Trim(), StringComparison.OrdinalIgnoreCase)) return Loc.T("Flt_WrongAuthor", createdByEmail, CreatedBy.Trim());
        return null;
    }

    // One line for the Start Copy summary and the report, e.g. "modified after 1/1/2024, only .docx, .pdf, up to 50 MB".
    public string Describe()
    {
        var parts = new List<string>();
        if (ModifiedAfter is { } a) parts.Add(Loc.T("Flt_DescAfter", a.ToString("d")));
        if (ModifiedBefore is { } b) parts.Add(Loc.T("Flt_DescBefore", b.ToString("d")));
        if (IncludeExtensions is { Count: > 0 }) parts.Add(Loc.T("Flt_DescInclude", string.Join(", ", IncludeExtensions.Select(e => "." + e))));
        if (ExcludeExtensions is { Count: > 0 }) parts.Add(Loc.T("Flt_DescExclude", string.Join(", ", ExcludeExtensions.Select(e => "." + e))));
        if (MinSizeBytes is { } mn) parts.Add(Loc.T("Flt_DescMin", SizeFormatter.FormatBytes(mn)));
        if (MaxSizeBytes is { } mx) parts.Add(Loc.T("Flt_DescMax", SizeFormatter.FormatBytes(mx)));
        if (!string.IsNullOrWhiteSpace(CreatedBy)) parts.Add(Loc.T("Flt_DescAuthor", CreatedBy.Trim()));
        return string.Join("; ", parts);
    }
}
