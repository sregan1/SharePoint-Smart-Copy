using System.IO;
using System.Text;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// The one place the copy report and the saved-run report are written as CSV. Written as UTF-8 WITH a byte-order mark:
// without it Excel assumes the ANSI code page and garbles accented, Cyrillic, CJK, Arabic and Hebrew file names.
public static class CsvReportExport
{
    public static string Field(string? value) => $"\"{(value ?? "").Replace("\"", "\"\"")}\"";

    // One row of the file-level report, in the column order of the (localized) header line.
    public static string Row(string? fileName, string? sourcePath, string? targetPath, object? status, int versionsCopied,
        string? error, object? permissionStatus, string? permissionDetails) =>
        $"{Field(fileName)},{Field(sourcePath)},{Field(targetPath)},{status},{versionsCopied},{Field(error)}," +
        $"{permissionStatus?.ToString() ?? ""},{Field(permissionDetails)}";

    // Saves a run's rows. A run over several sites gets a Site column in front (the header gains it too); a single-site run is
    // written exactly as before.
    public static void SaveWithSites(string path, string headerLine, IEnumerable<(string? Site, string Row)> rows)
    {
        var (header, lines) = WithSites(headerLine, rows);
        Save(path, header, lines);
    }

    private static (string Header, IEnumerable<string> Rows) WithSites(string headerLine, IEnumerable<(string? Site, string Row)> rows)
    {
        var list = rows.ToList();
        return list.Any(r => !string.IsNullOrEmpty(r.Site))
            ? (Field(Loc.T("Ui_SiteColumn")) + "," + headerLine, list.Select(r => Field(r.Site) + "," + r.Row))
            : (headerLine, list.Select(r => r.Row));
    }

    // A saved run's report, as History exports it.
    public static byte[] ReportBytes(SavedReport report)
    {
        var rows = report.Items.Select(i => ((string?)i.SiteLabel, Row(i.FileName, i.SourcePath, i.TargetPath, i.Status, i.VersionsCopied, i.ErrorMessage, i.PermissionStatus, i.PermissionDetails)));
        var (header, lines) = WithSites(Loc.T("Dlg_CsvHeader"), rows);
        return [.. Encoding.UTF8.GetPreamble(), .. Encoding.UTF8.GetBytes(Text(header, lines))];
    }

    // The pre-copy check's list of items to fix: where each one is, and why SharePoint would refuse it.
    public static void SavePrecheckList(string path, IEnumerable<PrecheckIssue> issues) =>
        Save(path, Loc.T("Ui_PrecheckCsvHeader"),
            issues.Select(i => $"{Field(i.SourcePath)},{Field(i.TargetPath)},{Field(i.Reason)}"));

    public static void Save(string path, string headerLine, IEnumerable<string> rows) =>
        File.WriteAllText(path, Text(headerLine, rows), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));

    private static string Text(string headerLine, IEnumerable<string> rows)
    {
        var sb = new StringBuilder();
        sb.AppendLine(headerLine);
        foreach (var row in rows) sb.AppendLine(row);
        return sb.ToString();
    }
}
