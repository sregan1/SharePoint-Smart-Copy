namespace SharePointSmartCopy.Models;

public class LibraryDefinition
{
    public string Title                { get; set; } = string.Empty;
    public string Description          { get; set; } = string.Empty;
    // The title as it is at the source (Title may be changed by the caller, e.g. a rename in the wizard): tells a rename from a plain copy.
    public string SourceTitle          { get; set; } = string.Empty;
    // The library URL name ("SiteAssets", "Shared Documents"): how an existing target library is recognized when its title differs.
    public string RootFolderName       { get; set; } = string.Empty;
    public string SourceDriveId        { get; set; } = string.Empty;
    public string SourceSiteUrl        { get; set; } = string.Empty;
    public string SourceListId         { get; set; } = string.Empty;
    public bool   EnableVersioning     { get; set; }
    public bool   EnableMinorVersions  { get; set; }
    public int    MajorVersionLimit    { get; set; }
    public int    MinorVersionLimit    { get; set; }   // how many major versions keep their drafts; 0 = no limit
    public List<ColumnDefinition> Columns { get; set; } = [];
}
