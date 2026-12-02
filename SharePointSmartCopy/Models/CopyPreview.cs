namespace SharePointSmartCopy.Models;

// What a copy would do, counted by "Run pre-copy check" without writing anything: how many files are new at the target, how many would replace
// or leave alone one that is already there (by the overwrite mode), and how many names "Fix invalid names" and "Keep both" would change.
public sealed record CopyPreview(int Checked, int Flagged, int New, int Replace, int Skip, int KeptBoth, int Renamed, int LeftOut);
