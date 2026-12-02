using CommunityToolkit.Mvvm.ComponentModel;
using System.Globalization;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.ViewModels;

// Partial class MainViewModel: "Only copy files that match" (the filter card on the Options step). The values are for the run being
// prepared and are NOT saved: a filter left on from an earlier session would silently skip files.
public partial class MainViewModel
{
    [ObservableProperty] private string _filterModifiedAfterText = string.Empty;
    [ObservableProperty] private string _filterModifiedBeforeText = string.Empty;
    [ObservableProperty] private string _filterIncludeExtensions = string.Empty;
    [ObservableProperty] private string _filterExcludeExtensions = string.Empty;
    [ObservableProperty] private string _filterMinSizeMb = string.Empty;
    [ObservableProperty] private string _filterMaxSizeMb = string.Empty;
    [ObservableProperty] private string _filterCreatedBy = string.Empty;

    partial void OnFilterModifiedAfterTextChanged(string value) => FilterChanged();
    partial void OnFilterModifiedBeforeTextChanged(string value) => FilterChanged();
    partial void OnFilterIncludeExtensionsChanged(string value) => FilterChanged();
    partial void OnFilterExcludeExtensionsChanged(string value) => FilterChanged();
    partial void OnFilterMinSizeMbChanged(string value) => FilterChanged();
    partial void OnFilterMaxSizeMbChanged(string value) => FilterChanged();
    partial void OnFilterCreatedByChanged(string value) => FilterChanged();

    private void FilterChanged()
    {
        OnPropertyChanged(nameof(FilterProblem));
        OnPropertyChanged(nameof(FilterSummary));
        OnPropertyChanged(nameof(StartCopySummary));
    }

    private static DateTimeOffset? ParseDate(string text, bool endOfDay)
    {
        if (!DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out var d)) return null;
        var local = d.Date.AddDays(endOfDay ? 1 : 0);   // "before 5/1" means up to and including 5/1
        return new DateTimeOffset(local, TimeZoneInfo.Local.GetUtcOffset(local));
    }

    private static long? ParseMegabytes(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out var mb) && mb >= 0 ? (long)(mb * 1024 * 1024) : null;

    // A value was typed but cannot be read: said under the card instead of silently ignoring the rule.
    public string FilterProblem
    {
        get
        {
            if (!string.IsNullOrWhiteSpace(FilterModifiedAfterText) && ParseDate(FilterModifiedAfterText, false) == null) return Loc.T("Flt_BadDate", FilterModifiedAfterText);
            if (!string.IsNullOrWhiteSpace(FilterModifiedBeforeText) && ParseDate(FilterModifiedBeforeText, true) == null) return Loc.T("Flt_BadDate", FilterModifiedBeforeText);
            if (!string.IsNullOrWhiteSpace(FilterMinSizeMb) && ParseMegabytes(FilterMinSizeMb) == null) return Loc.T("Flt_BadSize", FilterMinSizeMb);
            if (!string.IsNullOrWhiteSpace(FilterMaxSizeMb) && ParseMegabytes(FilterMaxSizeMb) == null) return Loc.T("Flt_BadSize", FilterMaxSizeMb);
            return string.Empty;
        }
    }

    // The rules as typed (null when none is set, so a run without a filter behaves exactly as before).
    public CopyFilter? BuildCopyFilter()
    {
        var filter = new CopyFilter(
            ModifiedAfter:     ParseDate(FilterModifiedAfterText, false),
            ModifiedBefore:    ParseDate(FilterModifiedBeforeText, true),
            IncludeExtensions: CopyFilter.ParseExtensions(FilterIncludeExtensions),
            ExcludeExtensions: CopyFilter.ParseExtensions(FilterExcludeExtensions),
            MinSizeBytes:      ParseMegabytes(FilterMinSizeMb),
            MaxSizeBytes:      ParseMegabytes(FilterMaxSizeMb),
            CreatedBy:         FilterCreatedBy);
        return filter.IsEmpty ? null : filter;
    }

    // The line under the card: what is applied ("Only files: modified after 1/1/2024; only .docx"), empty when no rule is set.
    public string FilterSummary => BuildCopyFilter() is { } f ? Loc.T("Flt_Summary", f.Describe()) : string.Empty;
}
