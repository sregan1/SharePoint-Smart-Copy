using System.Collections.Concurrent;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// "Fix links to copied content" (opt-in): a link that points at something this run copied is pointed at the copy, so it keeps working once the
// source is gone. It rewrites only links whose target is KNOWN to be part of this copy (the exact file or folder, or, for a Site or Library copy,
// the site it came from), and writes down every link it looked at, changed or not, with the reason.
//
//   Where it looks:  Word, Excel and PowerPoint files (hyperlinks, linked pictures and objects, HYPERLINK fields, HYPERLINK() formulas),
//                    list items' hyperlink columns and rich-text columns (href and src attributes).
//   What it leaves:  links to anything not copied, sharing links (/:w:/s/...), relative links, links to other websites, signed packages,
//                    password-protected and old binary Office files (.doc .xls .ppt), and files over 100 MB. Each is listed with its reason.

public enum LinkOutcome { Fixed, LeftNotCopied, LeftSharingLink, SkippedFile }

// One link the run looked at. Item is where it was found (the copied file's path, or the list and item); Where is the place inside it.
public sealed record LinkChange(string Item, string Where, string OldUrl, string? NewUrl, LinkOutcome Outcome, string Reason, string VerifyKey = "");

// What was copied where, so a link can be followed from the source to the copy.
public sealed class LinkMap
{
    private readonly ConcurrentDictionary<string, string> _items = new(StringComparer.OrdinalIgnoreCase);   // decoded absolute source URL -> absolute target URL
    private readonly List<(string Src, string Tgt)> _folders = [];                                          // longest prefix wins
    private readonly List<(string Src, string Tgt)> _sites = [];
    private readonly object _lock = new();

    public string SourceHost { get; private set; } = string.Empty;
    public int ItemCount => _items.Count;

    public void SetSourceHost(string siteUrl)
    {
        if (Uri.TryCreate(siteUrl, UriKind.Absolute, out var u)) SourceHost = u.Host;
    }

    private static string Decode(string url) { try { return Uri.UnescapeDataString(url); } catch (UriFormatException) { return url; } }

    // The path part encoded the way SharePoint writes it (spaces as %20, slashes kept).
    public static string EncodePath(string decodedPath) =>
        string.Join('/', decodedPath.Split('/').Select(s => Uri.EscapeDataString(s)));

    public void AddItem(string sourceUrl, string targetUrl)
    {
        if (string.IsNullOrWhiteSpace(sourceUrl) || string.IsNullOrWhiteSpace(targetUrl)) return;
        _items[Decode(sourceUrl).TrimEnd('/')] = targetUrl.TrimEnd('/');
    }

    public void AddFolder(string sourceUrl, string targetUrl)
    {
        if (string.IsNullOrWhiteSpace(sourceUrl) || string.IsNullOrWhiteSpace(targetUrl)) return;
        lock (_lock) _folders.Add((Decode(sourceUrl).TrimEnd('/'), targetUrl.TrimEnd('/')));
    }

    // A site copied as a whole keeps its structure, so everything under it maps by prefix.
    public void AddSite(string sourceSiteUrl, string targetSiteUrl)
    {
        if (string.IsNullOrWhiteSpace(sourceSiteUrl) || string.IsNullOrWhiteSpace(targetSiteUrl)) return;
        lock (_lock) _sites.Add((Decode(sourceSiteUrl).TrimEnd('/'), targetSiteUrl.TrimEnd('/')));
    }

    private static bool UnderPrefix(string path, string prefix) =>
        path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && (path.Length == prefix.Length || path[prefix.Length] is '/' or '?' or '#');

    // The copy's address for url, or null with the reason it was left. Looks at absolute (https://host/...) and server-relative (/sites/...)
    // addresses only; anything else (a relative link, mailto:, another website) is not this tool's business and returns
    // (null, null) so it is not even listed.
    public (string? NewUrl, LinkOutcome Outcome, string Reason)? Map(string rawUrl)
    {
        var url = rawUrl.Trim();
        if (url.Length == 0) return null;
        var serverRelative = url.StartsWith('/') && !url.StartsWith("//");
        string absolute;
        if (serverRelative) absolute = $"https://{SourceHost}{url}";
        else if (url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) absolute = "https://" + url[(url.IndexOf("://", StringComparison.Ordinal) + 3)..];
        else return null;
        if (!Uri.TryCreate(absolute, UriKind.Absolute, out var parsed)) return null;
        if (!parsed.Host.Equals(SourceHost, StringComparison.OrdinalIgnoreCase)) return null;   // another website, or another tenant: not ours to judge

        // the part after ? or #, kept as it is
        var cut = absolute.IndexOfAny(['?', '#']);
        var pathPart = cut >= 0 ? absolute[..cut] : absolute;
        var suffix = cut >= 0 ? absolute[cut..] : string.Empty;
        var decoded = Decode(pathPart).TrimEnd('/');

        // Sharing links (/:w:/s/Site/Eabc...) name the item by a token, not by its address.
        if (Regex.IsMatch(parsed.AbsolutePath, @"^/:[a-z]:/", RegexOptions.IgnoreCase))
            return (null, LinkOutcome.LeftSharingLink, Loc.T("Link_SharingLink"));

        string? target = null;
        string rule = string.Empty;
        if (_items.TryGetValue(decoded, out var exact)) { target = exact; rule = Loc.T("Link_RuleItem"); }
        else
        {
            (string Src, string Tgt)? bestFolder = null, bestSite = null;
            lock (_lock)
            {
                foreach (var f in _folders)
                    if (UnderPrefix(decoded, f.Src) && (bestFolder == null || f.Src.Length > bestFolder.Value.Src.Length)) bestFolder = f;
                foreach (var st in _sites)
                    if (UnderPrefix(decoded, st.Src) && (bestSite == null || st.Src.Length > bestSite.Value.Src.Length)) bestSite = st;
            }
            if (bestFolder is { } bf) { target = bf.Tgt + EncodePath(decoded[bf.Src.Length..]); rule = Loc.T("Link_RuleFolder"); }
            else if (bestSite is { } bs) { target = bs.Tgt + EncodePath(decoded[bs.Src.Length..]); rule = Loc.T("Link_RuleSite"); }
        }
        if (target == null) return (null, LinkOutcome.LeftNotCopied, Loc.T("Link_NotCopied"));

        // Same form as it was written: a server-relative link stays server-relative when the host does not change.
        var targetUri = new Uri(target.Contains("://") ? target : "https://" + target);
        var result = serverRelative && targetUri.Host.Equals(SourceHost, StringComparison.OrdinalIgnoreCase) ? targetUri.AbsolutePath : target;
        if (!serverRelative && url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && result.StartsWith("https://")) result = "http://" + result[8..];
        return (result + suffix, LinkOutcome.Fixed, rule);
    }
}

// The state of "Fix links" for the run in progress. One copy runs at a time in the app, so it is process-wide (like SiteUrlMap).
// Counts the links fixed in one file (the rewrite of a file runs while others run in parallel, so a global count cannot be diffed).
public sealed class LinkTally { public int Fixed; }

public static class LinkFixing
{
    public static bool Enabled { get; private set; }
    public static LinkMap Map { get; private set; } = new();
    private static readonly ConcurrentQueue<LinkChange> Changes = new();
    public static IReadOnlyCollection<LinkChange> All => Changes.ToArray();

    public static void Begin(bool enabled)
    {
        Enabled = enabled;
        Map = new LinkMap();
        while (Changes.TryDequeue(out _)) { }
        _fixedTotal = 0; _leftTotal = 0;
    }

    // After the run's report is written: nothing is mapped or recorded any more (the log is read before this).
    public static void End() => Enabled = false;

    private static int _fixedTotal, _leftTotal;
    public static void Record(LinkChange change)
    {
        Changes.Enqueue(change);
        if (change.Outcome == LinkOutcome.Fixed) Interlocked.Increment(ref _fixedTotal); else Interlocked.Increment(ref _leftTotal);
    }

    public static int FixedCount => Volatile.Read(ref _fixedTotal);
    public static int LeftCount => Volatile.Read(ref _leftTotal);

    // The report: every link looked at, in the order found.
    public static string[] CsvLines()
    {
        var lines = new List<string> { Loc.T("Link_CsvHeader") };
        foreach (var c in Changes)
            lines.Add(string.Join(',', CsvReportExport.Field(c.Item), CsvReportExport.Field(c.Where), CsvReportExport.Field(Loc.T("Link_Outcome_" + c.Outcome)),
                CsvReportExport.Field(c.OldUrl), CsvReportExport.Field(c.NewUrl), CsvReportExport.Field(c.Reason)));
        return lines.ToArray();
    }

    // ── what reads and rewrites ─────────────────────────────────────────────────────────────────────────

    public static string? FixUrl(string url, string item, string where, string verifyKey = "", LinkTally? tally = null)
    {
        if (!Enabled || Map.Map(url) is not { } r) return null;
        Record(new LinkChange(item, where, url, r.NewUrl, r.Outcome, r.Reason, verifyKey));
        if (r.Outcome == LinkOutcome.Fixed) { if (tally != null) tally.Fixed++; return r.NewUrl; }
        return null;
    }

    private static readonly Regex HrefSrc = new(@"(?<attr>\b(?:href|src))\s*=\s*(?<q>[""'])(?<url>.*?)\k<q>", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

    // Rich text (an HTML fragment): href and src attributes.
    public static string FixHtml(string html, string item, string where, string verifyKey = "")
    {
        if (!Enabled || string.IsNullOrEmpty(html) || html.IndexOf('<') < 0) return html;
        return HrefSrc.Replace(html, m =>
        {
            var raw = WebUtility.HtmlDecode(m.Groups["url"].Value);
            var fixedUrl = FixUrl(raw, item, $"{where} ({m.Groups["attr"].Value.ToLowerInvariant()})", verifyKey);
            return fixedUrl == null ? m.Value : $"{m.Groups["attr"].Value}={m.Groups["q"].Value}{WebUtility.HtmlEncode(fixedUrl).Replace("&#39;", "'")}{m.Groups["q"].Value}";
        });
    }

    private static readonly HashSet<string> OfficeExtensions = new(StringComparer.OrdinalIgnoreCase)
        { ".docx", ".docm", ".dotx", ".dotm", ".xlsx", ".xlsm", ".xltx", ".xltm", ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm" };
    private static readonly HashSet<string> LegacyOfficeExtensions = new(StringComparer.OrdinalIgnoreCase) { ".doc", ".dot", ".xls", ".xlt", ".ppt", ".pot", ".pps" };
    public const long MaxOfficeBytes = 100L * 1024 * 1024;

    public static bool IsCandidateFile(string fileName) =>
        Enabled && (OfficeExtensions.Contains(Path.GetExtension(fileName)) || LegacyOfficeExtensions.Contains(Path.GetExtension(fileName)));

    // Looks through one Office file and rewrites the links that point at copied content. Returns a NEW stream (position 0) when something was
    // changed, else null; the caller keeps using the original. Reports every link and every reason a file was not looked at.
    public static async Task<(MemoryStream? Stream, int Fixed)> FixOfficeAsync(Stream content, string fileName, string item, string verifyKey, CancellationToken ct)
    {
        if (!Enabled) return (null, 0);
        var ext = Path.GetExtension(fileName);
        if (LegacyOfficeExtensions.Contains(ext)) { Skip(item, Loc.T("Link_SkipLegacy"), verifyKey); return (null, 0); }
        if (!OfficeExtensions.Contains(ext)) return (null, 0);
        if (content.Length > MaxOfficeBytes) { Skip(item, Loc.T("Link_SkipTooBig"), verifyKey); return (null, 0); }

        var copy = new MemoryStream((int)Math.Min(content.Length, int.MaxValue));
        content.Position = 0;
        await content.CopyToAsync(copy, ct);
        copy.Position = 0;
        content.Position = 0;
        var changed = false;
        var tally = new LinkTally();
        try
        {
            using var zip = new ZipArchive(copy, ZipArchiveMode.Update, leaveOpen: true);
            if (zip.Entries.Any(e => e.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
            { Skip(item, Loc.T("Link_SkipSigned"), verifyKey); return (null, 0); }

            foreach (var entry in zip.Entries.ToList())
            {
                ct.ThrowIfCancellationRequested();
                var name = entry.FullName;
                var isRels = name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
                var isWordXml = name.StartsWith("word/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
                var isSheetXml = name.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
                if (!isRels && !isWordXml && !isSheetXml) continue;
                if (entry.Length > 50 * 1024 * 1024) continue;

                string text;
                using (var reader = new StreamReader(entry.Open(), new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true))
                    text = await reader.ReadToEndAsync(ct);
                var rewritten = isRels ? RewriteRels(text, name, item, verifyKey, tally) : RewriteFieldCodes(text, name, item, verifyKey, isSheetXml, tally);
                if (rewritten == null) continue;

                var written = entry.LastWriteTime;
                entry.Delete();
                var replacement = zip.CreateEntry(name, CompressionLevel.Optimal);
                replacement.LastWriteTime = written;
                await using var outStream = replacement.Open();
                await outStream.WriteAsync(new UTF8Encoding(false).GetBytes(rewritten), ct);
                changed = true;
            }
        }
        catch (InvalidDataException)
        {
            // Not a zip: a password-protected file (an encrypted package is an OLE container) or a damaged one.
            Skip(item, Loc.T("Link_SkipNotZip"), verifyKey);
            return (null, 0);
        }
        if (!changed) { copy.Dispose(); return (null, 0); }
        copy.Position = 0;
        return (copy, tally.Fixed);
    }

    private static void Skip(string item, string reason, string verifyKey) =>
        Record(new LinkChange(item, string.Empty, string.Empty, null, LinkOutcome.SkippedFile, reason, verifyKey));

    // Relationship files: <Relationship Id=".." Type=".../hyperlink" Target="https://..." TargetMode="External"/>
    private static string? RewriteRels(string xml, string part, string item, string verifyKey, LinkTally tally)
    {
        XDocument doc;
        try { doc = XDocument.Parse(xml, LoadOptions.PreserveWhitespace); }
        catch (System.Xml.XmlException) { return null; }
        var any = false;
        foreach (var rel in doc.Descendants().Where(e => e.Name.LocalName == "Relationship"))
        {
            if (!string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
            var target = (string?)rel.Attribute("Target");
            if (string.IsNullOrEmpty(target)) continue;
            var type = ((string?)rel.Attribute("Type") ?? string.Empty);
            var kind = type[(type.LastIndexOf('/') + 1)..];
            var fixedUrl = FixUrl(target, item, $"{part} ({kind})", verifyKey, tally);
            if (fixedUrl == null) continue;
            rel.SetAttributeValue("Target", fixedUrl);
            any = true;
        }
        return any ? (doc.Declaration != null ? doc.Declaration + Environment.NewLine : string.Empty) + doc.Root!.ToString(SaveOptions.DisableFormatting) : null;
    }

    private static readonly Regex UrlInText = new(@"https?://[^\s""'<>&\\]+(?:&amp;[^\s""'<>&\\]+)*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex InstrText = new(@"(<w:instrText\b[^>]*>)(.*?)(</w:instrText>)", RegexOptions.Singleline | RegexOptions.Compiled);
    private static readonly Regex InstrAttr = new(@"(w:instr\s*=\s*"")([^""]*)("")", RegexOptions.Compiled);
    private static readonly Regex Formula = new(@"(<f\b[^>]*>)(.*?)(</f>)", RegexOptions.Singleline | RegexOptions.Compiled);

    // Word: HYPERLINK / INCLUDETEXT / LINK field codes. Excel: HYPERLINK("url", ...) formulas. The XML is edited as text so nothing else in the part changes.
    private static string? RewriteFieldCodes(string xml, string part, string item, string verifyKey, bool sheet, LinkTally tally)
    {
        var any = false;
        string FixInside(string inner, string where)
        {
            return UrlInText.Replace(inner, m =>
            {
                var raw = m.Value.Replace("&amp;", "&");
                var fixedUrl = FixUrl(raw, item, where, verifyKey, tally);
                if (fixedUrl == null) return m.Value;
                any = true;
                return fixedUrl.Replace("&", "&amp;");
            });
        }
        if (sheet)
            xml = Formula.Replace(xml, m => m.Groups[2].Value.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase)
                ? m.Groups[1].Value + FixInside(m.Groups[2].Value, part + " (HYPERLINK formula)") + m.Groups[3].Value
                : m.Value);
        else
        {
            xml = InstrText.Replace(xml, m => m.Groups[1].Value + FixInside(m.Groups[2].Value, part + " (field code)") + m.Groups[3].Value);
            xml = InstrAttr.Replace(xml, m => m.Groups[1].Value + FixInside(m.Groups[2].Value, part + " (field code)") + m.Groups[3].Value);
        }
        return any ? xml : null;
    }
}
