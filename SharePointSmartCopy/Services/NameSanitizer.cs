using System.IO;
using System.Text;

namespace SharePointSmartCopy.Services;

// "Fix invalid names automatically": turns a file or folder name SharePoint would refuse at the destination into one it accepts, the same way
// every time (so the folder a file is copied into, the folder's own dates and permissions and the verification all agree on the new name).
// Pure and deterministic: no state, nothing is looked up. It repairs what CopyService.FindDestinationNameProblem flags (leading or trailing
// spaces, a trailing period, a name over 255 characters, a path over 400) plus characters and names SharePoint never takes.
public static class NameSanitizer
{
    // Characters SharePoint does not allow in a file or folder name.
    private static readonly char[] IllegalChars = ['"', '*', ':', '<', '>', '?', '/', '\\', '|'];

    // Names Windows and SharePoint reserve (with or without an extension), and the ones SharePoint uses itself.
    private static readonly HashSet<string> ReservedNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "CON", "PRN", "AUX", "NUL", ".lock", "desktop.ini",
        "COM0", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT0", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
    };

    // One name (no '/'): the repaired name, or the same string when it is already fine.
    public static string FixSegment(string segment)
    {
        if (string.IsNullOrEmpty(segment)) return segment;
        var sb = new StringBuilder(segment.Length);
        foreach (var ch in segment) sb.Append(Array.IndexOf(IllegalChars, ch) >= 0 || char.IsControl(ch) ? '_' : ch);
        var s = sb.ToString().Trim();                     // char.Trim covers Unicode spaces (non-breaking and others)
        s = s.TrimEnd('.', ' ');                          // a trailing period, and any space the period was hiding
        s = s.TrimStart();
        if (s.StartsWith("~$", StringComparison.Ordinal)) s = "_" + s[2..];   // Office lock-file prefix
        if (s.Contains("_vti_", StringComparison.OrdinalIgnoreCase)) s = s.Replace("_vti_", "_vt_", StringComparison.OrdinalIgnoreCase);
        var stem = Path.GetFileNameWithoutExtension(s);
        if (ReservedNames.Contains(s) || ReservedNames.Contains(stem)) s = "_" + s;
        if (s.Length == 0) s = "_";
        if (s.Length > CopyService.MaxNameSegmentLength) s = Shorten(s, CopyService.MaxNameSegmentLength);
        return s;
    }

    // A folder path ('/'-separated, each segment repaired).
    public static string FixFolderPath(string path)
    {
        if (string.IsNullOrEmpty(path)) return path;
        var parts = path.Split('/');
        for (var i = 0; i < parts.Length; i++)
            if (parts[i].Length > 0) parts[i] = FixSegment(parts[i]);
        return string.Join('/', parts);
    }

    // A file name: repaired like a segment and, if the whole destination path (library URL + folders + name) would pass 400 characters,
    // shortened (the extension is kept). folderPath is the already repaired folder the file goes into.
    public static string FixLeaf(string name, string libraryServerRelativeUrl, string folderPath)
    {
        var fixedName = FixSegment(name);
        if (string.IsNullOrEmpty(libraryServerRelativeUrl)) return fixedName;
        var folderLength = (folderPath ?? string.Empty).Split('/', StringSplitOptions.RemoveEmptyEntries).Sum(p => p.Length + 1);
        var room = CopyService.MaxServerRelativePathLength - libraryServerRelativeUrl.TrimEnd('/').Length - folderLength - 1;
        return room >= 8 && fixedName.Length > room ? Shorten(fixedName, room) : fixedName;
    }

    // Cuts a name to maxLength characters and keeps a short extension ("long name....docx" -> "long na….docx" without the dots, no ellipsis char).
    private static string Shorten(string name, int maxLength)
    {
        var ext = Path.GetExtension(name);
        if (ext.Length > 12 || ext.Length >= maxLength) ext = string.Empty;
        var stem = name[..^ext.Length];
        var keep = Math.Max(1, maxLength - ext.Length);
        return (stem.Length > keep ? stem[..keep].TrimEnd('.', ' ') : stem) + ext;
    }
}
