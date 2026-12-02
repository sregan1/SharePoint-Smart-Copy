namespace SharePointSmartCopy.Models;

// Site scope: which part of a site is copied. Null on a site pair = the whole site. Otherwise only the libraries named here, each either
// whole (null) or limited to some folders and files, given as paths from the library's root ("Projects/2024").
public sealed class ContentSelection
{
    public Dictionary<string, List<string>?> Libraries { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    // Custom lists to copy, by title. Null = every list of the site.
    public HashSet<string>? ListTitles { get; set; }
    public bool IncludesList(string listTitle) => ListTitles == null || ListTitles.Contains(listTitle);

    public bool Includes(string libraryTitle) => Libraries.ContainsKey(libraryTitle);
    public List<string>? PathsFor(string libraryTitle) => Libraries.TryGetValue(libraryTitle, out var p) ? p : null;
    public int ChoiceCount => Libraries.Values.Sum(p => p?.Count ?? 0);
}

// The test the copy scan makes for every entry of a library when only some folders and files are chosen.
public static class PathScope
{
    // A path is copied when it is a chosen folder or file, or lies inside a chosen folder.
    public static bool Allows(IReadOnlyList<string>? chosen, string relativePath)
    {
        if (chosen == null) return true;
        foreach (var p in chosen)
            if (relativePath.Equals(p, StringComparison.OrdinalIgnoreCase) || relativePath.StartsWith(p + "/", StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    // A folder above a chosen path: it is not copied for its own sake, but its own properties are still read for the folders below it.
    public static bool IsAncestor(IReadOnlyList<string>? chosen, string relativePath)
    {
        if (chosen == null) return true;
        if (relativePath.Length == 0) return true;
        foreach (var p in chosen)
            if (p.StartsWith(relativePath + "/", StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }
}
