using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Workflows;

public sealed record Change(string Category, string From, string To, int Count);

// Applies a FlowMapping to a flow definition. Pure and offline: the original JSON is never modified in place
// by callers; RewritePackage writes a new .zip and leaves the source package untouched.
public static partial class FlowRewriter
{
    // Column renames done by the "anywhere" pass (every expression in the flow) are reported under their own category: that pass
    // cannot tell which list a "body/Title" belongs to, so it can also rename the same-named column of a different list.
    // The report asks the user to review these (see ToMarkdown).
    public const string GlobalColumnCategory = "Column (anywhere)";
    // The fields a step stopped writing because the target list has no such column.
    public const string OmittedCategory = "Column left out (not on the target list)";
    // A left-out column the step still names in its $filter / $orderby / $select: the import works, the step fails at run time.
    public const string OmittedQueryCategory = "Column left out but still used in a query (fails when the flow runs)";
    // A flow file in the package that could not be read: copied unchanged.
    // A written field whose key changed shape because the target column is of another kind (choice <-> text, number, date...).
    public const string ValueFormCategory = "Column value form changed (the target column is of another type)";
    public const string UnreadableCategory = "Not rewritten (the flow file could not be read)";

    public static List<Change> Apply(JsonObject flow, FlowMapping map)
    {
        var counts = new Dictionary<(string Cat, string From, string To), int>();
        void Hit(string cat, string from, string to, int n = 1)
        {
            if (n <= 0) return;
            counts[(cat, from, to)] = counts.GetValueOrDefault((cat, from, to)) + n;
        }

        // Every value mapping in one simultaneous pass, so a replaced value is never matched again (HR->HR2 together
        // with HR2->HR3 stays HR->HR2), and each value only matches whole (sites/HR does not touch sites/HRTeam).
        var (valueRx, rules) = BuildValueRules(map);
        string Transform(string s) => valueRx is null ? s : valueRx.Replace(s, m =>
        {
            for (var i = 0; i < rules.Count; i++)
                if (m.Groups["r" + i].Success)
                {
                    Hit(rules[i].Category, rules[i].From, rules[i].To);
                    return rules[i].To;
                }
            return m.Value;
        });

        // Global column renames (apply to expressions anywhere) and per-list renames (apply to the SharePoint
        // operation that targets that list: written fields and OData query text). Per-list wins over global.
        var activeColumns = FlowMapping.Active(map.Columns).Where(c => c.Value != FlowMapping.OmitColumn).ToList();
        var globalColumns = activeColumns.Count > 0
            ? ColumnReplacer(activeColumns, queryWords: false, (cat, from, to, n) => Hit(cat == "Column" ? GlobalColumnCategory : cat, from, to, n))
            : null;
        // Keys are list GUIDs compared ignoring case, and a hand-edited mapping can hold the same GUID twice in different
        // case: merge those instead of letting ToDictionary throw and fail the whole package.
        var perList = new Dictionary<string, List<KeyValuePair<string, string>>>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in map.ListColumns)
        {
            var active = FlowMapping.Active(kv.Value).ToList();
            perList[kv.Key] = perList.TryGetValue(kv.Key, out var earlier) ? [.. earlier, .. active] : active;
        }

        var requiredValues = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in map.RequiredValues) requiredValues[kv.Key] = kv.Value;
        var suffixMap = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in map.TargetColumnSuffixes) suffixMap[kv.Key] = kv.Value;

        // A list the flow names by TITLE (the step's table is a name, not a GUID): only that exact table value is replaced. A
        // title is ordinary text, so it is never replaced anywhere else in the flow.
        var titleLists = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (from, to) in FlowMapping.Active(map.Lists))
            if (!Guid.TryParse(from, out _)) titleLists[from] = to;

        // Query strings ($filter / $orderby / $select) already rewritten for their operation's own list: the global pass
        // must not rename them a second time (a per-list A -> B followed by a global B -> C).
        var handledQueries = new HashSet<JsonNode>(ReferenceEqualityComparer.Instance);

        void Walk(JsonNode node)
        {
            switch (node)
            {
                case JsonObject o:
                    if (o["inputs"] is JsonObject inp && inp["parameters"] is JsonObject prm && IsSharePoint(inp["host"]))
                    {
                        var cols = EffectiveColumns(prm, activeColumns, perList);
                        var stepList = prm["table"] is JsonValue stv && stv.TryGetValue<string>(out var stepTable) ? stepTable : null;
                        var suffixes = stepList is not null && suffixMap.TryGetValue(stepList, out var stepSuffixes) ? stepSuffixes : null;
                        if (cols.Count > 0 || suffixes is not null)
                            RenameColumnKeys(prm, cols, suffixes, Hit);          // written fields: item/<Column>[/Value]
                        if (cols.Count > 0)
                        {
                            RewriteQueryParameters(prm, cols.Where(c => c.Value != FlowMapping.OmitColumn).ToList(), Hit);    // $filter / $orderby / $select
                            ReportOmittedInQueries(prm, cols, Hit);
                            foreach (var q in new[] { "$filter", "$orderby", "$select" })
                                if (prm[q] is JsonValue qv) handledQueries.Add(qv);
                        }
                        AddRequiredValues(inp, prm, requiredValues, suffixes, Hit);
                        if (prm["table"] is JsonValue tbv && tbv.TryGetValue<string>(out var tbl) && titleLists.TryGetValue(tbl, out var toList))
                        {
                            prm["table"] = toList;
                            Hit("List", tbl, toList, 1);
                        }
                    }

                    foreach (var key in o.Select(kv => kv.Key).ToList())
                    {
                        var child = o[key];
                        if (child is JsonValue v && v.TryGetValue<string>(out var s))
                        {
                            var t = Transform(s);
                            if (globalColumns is not null && !handledQueries.Contains(v)) t = globalColumns(t);
                            if (t != s) o[key] = t;
                        }
                        else if (child is not null) Walk(child);
                    }
                    break;
                case JsonArray a:
                    for (var i = 0; i < a.Count; i++)
                    {
                        if (a[i] is JsonValue v && v.TryGetValue<string>(out var s))
                        {
                            var t = Transform(s);
                            if (globalColumns is not null) t = globalColumns(t);
                            if (t != s) a[i] = t;
                        }
                        else if (a[i] is not null) Walk(a[i]!);
                    }
                    break;
            }
        }

        Walk(flow);
        return counts.Select(kv => new Change(kv.Key.Cat, kv.Key.From, kv.Key.To, kv.Value))
            .OrderBy(c => c.Category).ThenBy(c => c.From).ToList();
    }

    // A "Create item" step on a list whose target requires a column the step does not set gets that column, with the value the
    // user typed. Runs before the list ID is replaced, so the table is still the source list's GUID.
    private static void AddRequiredValues(JsonObject inp, JsonObject prm, Dictionary<string, Dictionary<string, string>> required,
                                          Dictionary<string, string>? suffixes, Action<string, string, string, int> hit)
    {
        if (inp["host"]?["operationId"]?.GetValue<string>() != "PostItem" || prm.ContainsKey("item")) return;
        if (prm["table"] is not JsonValue tv || !tv.TryGetValue<string>(out var table) || !required.TryGetValue(table, out var values)) return;
        foreach (var (column, value) in values.Where(kv => !string.IsNullOrWhiteSpace(kv.Value)))
        {
            var has = prm.Select(kv => kv.Key).Any(k => k == "item/" + column || k.StartsWith("item/" + column + "/", StringComparison.Ordinal));
            if (has) continue;
            // A choice column takes its value under /Value.
            prm["item/" + column + (suffixes is not null && suffixes.TryGetValue(column, out var shape) && shape.Length > 0 ? "/" + shape : "")] = value;
            hit("Required value", column, value, 1);
        }
    }

    // A column left out of the steps (not on the target list) that this step still names in its query text: the import works,
    // but the step fails when the flow runs. Nothing is removed from a query (that would change which items it finds); it is
    // reported instead.
    private static void ReportOmittedInQueries(JsonObject prm, List<KeyValuePair<string, string>> cols, Action<string, string, string, int> hit)
    {
        foreach (var (column, _) in cols.Where(c => c.Value == FlowMapping.OmitColumn))
            foreach (var key in new[] { "$filter", "$orderby", "$select" })
                if (prm[key] is JsonValue v && v.TryGetValue<string>(out var text)
                    && Regex.IsMatch(text, $@"(?<![\w]){Regex.Escape(column)}(?![\w])"))
                    hit(OmittedQueryCategory, column, key, 1);
    }

    private static bool IsSharePoint(JsonNode? host) =>
        (host as JsonObject)?["apiId"]?.GetValue<string>()?.EndsWith("shared_sharepointonline", StringComparison.Ordinal) == true;

    private static void RenameColumnKeys(JsonObject prm, List<KeyValuePair<string, string>> cols, Dictionary<string, string>? suffixes,
                                         Action<string, string, string, int> hit)
    {
        var keys = prm.Select(kv => kv.Key).Where(k => k.StartsWith("item/", StringComparison.Ordinal)).ToList();
        // A column the target list does not have, chosen as "leave out": the step stops writing it (item/<Column> and
        // item/<Column>/Value), because the import would otherwise fail on a field the list has no definition for.
        foreach (var key in keys.ToList())
        {
            var rest0 = key["item/".Length..];
            var slash0 = rest0.IndexOf('/');
            var col0 = slash0 > 0 ? rest0[..slash0] : rest0;
            if (cols.FirstOrDefault(c => c.Key == col0) is { Key: not null } m0 && m0.Value == FlowMapping.OmitColumn)
            {
                prm.Remove(key);
                keys.Remove(key);
                hit(OmittedCategory, col0, "(left out)", 1);
            }
        }
        // Plan every rename first, then apply them together: moving keys one at a time let A->B overwrite a step's own
        // B value, and a chain A->B, B->C moved A's value on to C.
        var plan = new Dictionary<string, (string NewKey, string Col, string NewCol, bool Shape)>(StringComparer.Ordinal);
        foreach (var key in keys)
        {
            var rest = key["item/".Length..];
            var slash = rest.IndexOf('/');
            var col = slash > 0 ? rest[..slash] : rest;
            var map = cols.FirstOrDefault(c => c.Key == col);
            var newCol = map.Key is null ? col : map.Value;
            var oldTail = slash > 0 ? rest[slash..] : "";
            var newTail = oldTail;
            // A plain field and a choice field differ in the key: item/Col against item/Col/Value. The target column's own kind
            // decides, so a choice written as .../Value into a text column (or the reverse) is corrected here.
            if (suffixes is not null && suffixes.TryGetValue(newCol, out var want) && (oldTail is "" or "/Value"))
                newTail = want.Length > 0 ? "/" + want : "";
            if (map.Key is null && newTail == oldTail) continue;
            plan[key] = ("item/" + newCol + newTail, col, newCol, newTail != oldTail);
        }
        // A rename whose new key is already taken (by a key that stays, or by another rename) would overwrite a value:
        // leave that key alone and say so. Repeat, because leaving one key in place can block another rename.
        bool changed;
        do
        {
            changed = false;
            var staying = keys.Where(k => !plan.ContainsKey(k)).ToHashSet(StringComparer.Ordinal);
            var claimed = new HashSet<string>(StringComparer.Ordinal);
            foreach (var (oldKey, p) in plan.ToList())
            {
                if (staying.Contains(p.NewKey) || !claimed.Add(p.NewKey))
                {
                    plan.Remove(oldKey);
                    hit("Column (not renamed: the new name is already used in this step)", p.Col, p.NewCol, 1);
                    changed = true;
                }
            }
        } while (changed);

        var values = plan.Keys.ToDictionary(k => k, k => prm[k], StringComparer.Ordinal);
        foreach (var k in plan.Keys) prm.Remove(k);
        foreach (var (oldKey, p) in plan)
        {
            prm[p.NewKey] = values[oldKey];   // JsonObject keeps insertion order; moved to the end, which is harmless for parameters
            if (p.Col != p.NewCol) hit("Column", p.Col, p.NewCol, 1);
            if (p.Shape) hit(ValueFormCategory, oldKey, p.NewKey, 1);
        }
    }

    // The column renames that apply to one SharePoint operation: its own list's renames, plus any global rename
    // not overridden for that list. The list is identified by the literal source GUID in the operation's `table`.
    private static List<KeyValuePair<string, string>> EffectiveColumns(
        JsonObject prm, List<KeyValuePair<string, string>> global,
        Dictionary<string, List<KeyValuePair<string, string>>> perList)
    {
        var table = prm["table"] is JsonValue tv && tv.TryGetValue<string>(out var t) ? t : null;
        if (table is null || !perList.TryGetValue(table, out var own) || own.Count == 0) return global;
        var overridden = own.Select(kv => kv.Key).ToHashSet(StringComparer.Ordinal);
        return own.Concat(global.Where(kv => !overridden.Contains(kv.Key))).ToList();
    }

    private static void RewriteQueryParameters(JsonObject prm, List<KeyValuePair<string, string>> cols, Action<string, string, string, int> hit)
    {
        var replace = ColumnReplacer(cols, queryWords: true, hit);
        foreach (var key in new[] { "$filter", "$orderby", "$select" })
            if (prm[key] is JsonValue v && v.TryGetValue<string>(out var s))
            {
                var t = replace(s);
                if (t != s) prm[key] = t;
            }
    }

    // One simultaneous pass, so a rename can never be renamed again (A->B together with B->C stays A->B).
    // Matches 'body/<Column>' reads (optionally followed by /Value, /Id ...), the reads of an item inside a loop or of the
    // trigger's item (items('Apply_to_each')?['<Column>'], item()?['<Column>'], triggerBody()?['<Column>']) and, for OData
    // query text, bare column names. The regex is built once per caller, not once per string.
    private static Func<string, string> ColumnReplacer(List<KeyValuePair<string, string>> cols, bool queryWords, Action<string, string, string, int> hit)
    {
        if (cols.Count == 0) return s => s;
        var lookup = cols.GroupBy(c => c.Key, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First().Value, StringComparer.Ordinal);
        var names = string.Join("|", lookup.Keys.OrderByDescending(k => k.Length).Select(Regex.Escape));
        var rxBody = new Regex($@"(?<=body/)(?<n>{names})(?=['/])|(?<=(?:items\('[^']*'\)|item\(\)|triggerBody\(\))\?\[')(?<n>{names})(?=')");
        // Inside a step's query, only 'body/<Column>' reads are renamed in quoted text and embedded expressions: a loop or
        // trigger read there (triggerBody()?['Title']) belongs to another list, and this step's own mapping must not touch it.
        var rxBodyOnly = new Regex($@"(?<=body/)(?<n>{names})(?=['/])");
        var rxWords = queryWords ? new Regex($@"(?<=body/)(?<n>{names})(?=['/])|(?<![\w])(?<n>{names})(?![\w])") : rxBody;
        string Sub(Regex rx, string text) => rx.Replace(text, m =>
        {
            var from = m.Groups["n"].Value;
            var to = lookup[from];
            hit("Column", from, to, 1);
            return to;
        });
        if (!queryWords) return s => Sub(rxBody, s);
        // OData text: a bare word is a column only OUTSIDE single-quoted literals ("Category eq 'Approval'" must keep its
        // value). The 'body/<Column>' form is safe everywhere, so quoted stretches still get that one.
        // An embedded expression (Title eq '@{triggerBody()?['Title']}') is not OData: its own quotes must not flip the
        // literal/column state, and the names inside it are the trigger's or another step's, so only 'body/<Column>' reads
        // are renamed there. Inside a literal, '' is an escaped quote, not its end.
        return s =>
        {
            var sb = new System.Text.StringBuilder(s.Length);
            var inQuote = false;
            var segStart = 0;
            void Flush(int end) { if (end > segStart) sb.Append(Sub(inQuote ? rxBodyOnly : rxWords, s[segStart..end])); }
            for (var i = 0; i < s.Length; i++)
            {
                if (s[i] == '@' && i + 1 < s.Length && s[i + 1] == '{')
                {
                    Flush(i);
                    var end = ExpressionEnd(s, i + 2);
                    sb.Append(Sub(rxBodyOnly, s[i..end]));
                    segStart = end;
                    i = end - 1;
                    continue;
                }
                if (s[i] != '\'') continue;
                if (inQuote && i + 1 < s.Length && s[i + 1] == '\'') { i++; continue; }   // '' inside a literal
                Flush(i);
                sb.Append('\'');
                segStart = i + 1;
                inQuote = !inQuote;
            }
            Flush(s.Length);
            return sb.ToString();
        };
    }

    // The index just past the '}' that closes an "@{" expression starting at `from` (braces inside the expression's own
    // quoted strings do not count). Unclosed: the end of the text.
    private static int ExpressionEnd(string s, int from)
    {
        var depth = 1;
        var quoted = false;
        for (var i = from; i < s.Length; i++)
        {
            var c = s[i];
            if (c == '\'') { quoted = !quoted; continue; }
            if (quoted) continue;
            if (c == '{') depth++;
            else if (c == '}' && --depth == 0) return i + 1;
        }
        return s.Length;
    }

    private sealed record ValueRule(string Category, string From, string To);

    // Builds one alternation over every active value mapping (longest first, so a URL wins over its parent URL).
    // Each kind gets its own boundaries and case rules:
    //   sites, emails, list/tenant GUIDs: case-insensitive (SharePoint URLs and GUIDs are), whole value only;
    //   form IDs and free text: exact case (form IDs are base64url, where case matters).
    // Email domains apply only to addresses not mapped individually: the address rule matches first, at the
    // start of the address, and consumes it.
    private static (Regex? Rx, List<ValueRule> Rules) BuildValueRules(FlowMapping map)
    {
        var entries = new List<(ValueRule Rule, string Pattern)>();
        void Add(string cat, Dictionary<string, string> m, Func<string, string> pattern)
        {
            foreach (var (from, to) in FlowMapping.Active(m))
                entries.Add((new ValueRule(cat, from, to), pattern(Regex.Escape(from))));
        }

        // A site name continues with a letter, digit, "_", "~", "-", "%" (an encoded space: sites/HR%20Team) or "." + more name
        // (sites/HR.Team); anything else (a space, a quote, "/", the end of a sentence) ends it.
        // A tenant-root site (no path) must not also rewrite the sub-sites under it (/sites/X, /teams/X) that have their own row.
        Add("Site", map.Sites, e => $@"(?i:{e})(?![A-Za-z0-9_~%-])(?!\.[A-Za-z0-9_~%-]){(e.IndexOf('/', e.IndexOf("//", StringComparison.Ordinal) + 2) < 0 ? "(?!/(?i:sites|teams)/)" : "")}");
        // The GUID is also found URL-encoded in a link ("%7B<guid>%7D"), where the "B" of "%7B" is a hex digit.
        Add("List", map.Lists.Where(kv => Guid.TryParse(kv.Key, out _)).ToDictionary(kv => kv.Key, kv => kv.Value), e => $@"(?:(?<![0-9A-Fa-f-])|(?<=%7[Bb]))(?i:{e})(?![0-9A-Fa-f-])");
        Add("Form", map.Forms, e => $@"(?<![A-Za-z0-9_-]){e}(?![A-Za-z0-9_-])");
        Add("Email", map.Emails, e => $@"(?<![\w.%+-])(?i:{e})(?![\w-]|\.[\w-])");
        Add("Text", map.Text, e => e);
        Add("Tenant", map.TenantIds, e => $@"(?<![0-9A-Fa-f-])(?i:{e})(?![0-9A-Fa-f-])");
        // The tenant GUID also appears without dashes in resource paths (e.g. .../resourceGroups/<tenant>-<user>).
        Add("Tenant (no dashes)", FlowMapping.Active(map.TenantIds)
                .ToDictionary(kv => kv.Key.Replace("-", ""), kv => kv.Value.Replace("-", "")),
            e => $@"(?<![0-9A-Fa-f])(?i:{e})(?![0-9A-Fa-f])");
        Add("EmailDomain", map.EmailDomains, e => $@"(?<=@)(?i:{e})(?![\w-]|\.[\w-])");   // not contoso.com.au for contoso.com

        if (entries.Count == 0) return (null, []);
        var ordered = entries.OrderByDescending(x => x.Rule.From.Length).ToList();
        var pattern = string.Join("|", ordered.Select((x, i) => $"(?<r{i}>{x.Pattern})"));
        return (new Regex(pattern, RegexOptions.CultureInvariant), ordered.Select(x => x.Rule).ToList());
    }

    // Writes a copy of the package with each flow's definition.json rewritten. All other entries are copied as-is.
    // Connections stay unbound by design: they must be recreated in the target tenant on import.
    public static List<(string Flow, List<Change> Changes)> RewritePackage(string srcZip, string dstZip, FlowMapping map)
    {
        var results = new List<(string, List<Change>)>();
        using var src = ZipFile.OpenRead(srcZip);
        using var dstStream = File.Create(dstZip);
        using var dst = new ZipArchive(dstStream, ZipArchiveMode.Create);
        foreach (var entry in src.Entries)
        {
            if (entry.FullName.EndsWith('/')) continue;   // directory marker
            byte[] bytes;
            using (var ms = new MemoryStream()) { using var s = entry.Open(); s.CopyTo(ms); bytes = ms.ToArray(); }

            // Only entries that really hold a flow are rewritten (a Workflows/ file without a definition is copied as-is).
            JsonObject? json = null;
            if (FlowScanner.IsFlowEntry(entry.FullName))
            {
                try { json = FlowScanner.TryParseFlow(Encoding.UTF8.GetString(bytes).TrimStart('﻿')); }
                catch (Exception ex) when (ex is JsonException or InvalidOperationException or FormatException)
                {
                    // Copied unchanged, and the report says so, instead of failing the whole package.
                    results.Add((FlowScanner.NameFromEntry(entry.FullName), [new Change(UnreadableCategory, entry.FullName, ex.Message, 1)]));
                }
            }
            if (json is not null)
            {
                var hasBom = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF;
                var name = json["properties"]?["displayName"]?.GetValue<string>() ?? FlowScanner.NameFromEntry(entry.FullName);
                var changes = Apply(json, map);
                results.Add((name, changes));
                var text = json.ToJsonString(new JsonSerializerOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping });
                bytes = (hasBom ? Encoding.UTF8.GetPreamble() : []).Concat(Encoding.UTF8.GetBytes(text)).ToArray();
            }

            // The solution's environment variables hold the site / list a flow takes from @parameters(...): rewrite their values with
            // the same mapping, so the package does not keep pointing at the source (and the leftover check below can see them).
            if (FlowScanner.IsEnvironmentVariableEntry(entry.FullName))
            {
                var (rewritten, envChanges) = RewriteEnvironmentVariableText(bytes, map);
                if (envChanges.Count > 0)
                {
                    bytes = rewritten;
                    results.Add((FlowScanner.EnvironmentVariablesName, envChanges));
                }
            }

            var outEntry = dst.CreateEntry(entry.FullName, CompressionLevel.Optimal);
            using var os = outEntry.Open();
            os.Write(bytes);
        }
        return results;
    }

    // Applies the value mapping to the text of an environment-variable file (XML or JSON), keeping its encoding and BOM.
    private static (byte[] Bytes, List<Change> Changes) RewriteEnvironmentVariableText(byte[] bytes, FlowMapping map)
    {
        var (valueRx, rules) = BuildValueRules(map);
        if (valueRx is null) return (bytes, []);
        var hasBom = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF;
        var text = Encoding.UTF8.GetString(bytes, hasBom ? 3 : 0, bytes.Length - (hasBom ? 3 : 0));
        var counts = new Dictionary<(string Cat, string From, string To), int>();
        var rewritten = valueRx.Replace(text, m =>
        {
            for (var i = 0; i < rules.Count; i++)
                if (m.Groups["r" + i].Success)
                {
                    counts[(rules[i].Category, rules[i].From, rules[i].To)] = counts.GetValueOrDefault((rules[i].Category, rules[i].From, rules[i].To)) + 1;
                    return rules[i].To;
                }
            return m.Value;
        });
        if (counts.Count == 0) return (bytes, []);
        var changes = counts.Select(kv => new Change(kv.Key.Cat, kv.Key.From, kv.Key.To, kv.Value)).ToList();
        return ((hasBom ? Encoding.UTF8.GetPreamble() : []).Concat(Encoding.UTF8.GetBytes(rewritten)).ToArray(), changes);
    }

    // Rescans a rewritten package and returns every value that still equals a source value in the mapping
    // (mapped or not), so the report can flag anything left pointing at the source tenant. Values deliberately
    // mapped to themselves (a site or list that is not moving) are not leftovers, and neither is a URL under a
    // target site that happens to start with a source URL (sites/HR -> sites/HR-New).
    public static List<Finding> FindLeftovers(string rewrittenZip, FlowMapping map) =>
        FindLeftoversCore(FlowScanner.ScanPackage(rewrittenZip), () => ReadFlowTexts(rewrittenZip), map);

    // Same check for flows that never touched a zip (live copy): the rewritten flow JSON objects, by display name.
    public static List<Finding> FindLeftovers(IEnumerable<(string Name, JsonObject Flow)> rewrittenFlows, FlowMapping map)
    {
        var flows = rewrittenFlows.ToList();
        var scans = flows.Select(f => FlowScanner.ScanFlow(f.Name, f.Flow, false, f.Name));
        return FindLeftoversCore(scans, () => flows.Select(f => (f.Name, f.Flow.ToJsonString())), map);
    }

    private static IEnumerable<(string Name, string Text)> ReadFlowTexts(string zipPath)
    {
        using var zip = ZipFile.OpenRead(zipPath);
        foreach (var entry in zip.Entries)
        {
            if (entry.FullName.EndsWith('/') || !(FlowScanner.IsFlowEntry(entry.FullName) || FlowScanner.IsEnvironmentVariableEntry(entry.FullName))) continue;
            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            yield return (entry.FullName, reader.ReadToEnd());
        }
    }

    private static List<Finding> FindLeftoversCore(IEnumerable<FlowScan> scans, Func<IEnumerable<(string Name, string Text)>> rawFlowTexts, FlowMapping map)
    {
        static IEnumerable<string> Moving(Dictionary<string, string> m, StringComparison cmp) =>
            m.Where(kv => !string.Equals(kv.Key.TrimEnd('/'), kv.Value.Trim().TrimEnd('/'), cmp)).Select(kv => kv.Key);

        var ignoreCase = new HashSet<string>(
            Moving(map.Lists, StringComparison.OrdinalIgnoreCase)
                .Concat(Moving(map.Emails, StringComparison.OrdinalIgnoreCase))
                .Concat(Moving(map.TenantIds, StringComparison.OrdinalIgnoreCase)), StringComparer.OrdinalIgnoreCase);
        var exact = new HashSet<string>(
            Moving(map.Forms, StringComparison.Ordinal).Concat(Moving(map.Text, StringComparison.Ordinal)), StringComparer.Ordinal);
        var sourceSites = Moving(map.Sites, StringComparison.OrdinalIgnoreCase).Select(k => k.TrimEnd('/')).ToList();
        var targetSites = map.Sites.Values.Where(v => !string.IsNullOrWhiteSpace(v)).Select(v => v.Trim().TrimEnd('/')).ToList();

        bool IsSourceSite(string value) =>
            sourceSites.Any(k => IsUrlUnder(value, k)) && !targetSites.Any(t => IsUrlUnder(value, t) && t.Length >= LongestSource(value));
        int LongestSource(string value) => sourceSites.Where(k => IsUrlUnder(value, k)).Max(k => k.Length);

        var leftovers = scans
            .SelectMany(s => s.Findings)
            .Where(f => f.Kind != FindingKind.ConnectionRef
                        && (ignoreCase.Contains(f.Value) || exact.Contains(f.Value) || IsSourceSite(f.Value)))
            .ToList();

        // A site URL can also sit URL-encoded inside a link ("https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FHR"). The
        // rewrite does not change that form, and the scan above does not see it, so look for it in the raw text and flag it.
        if (sourceSites.Count > 0) leftovers.AddRange(FindEncodedSiteUrls(rawFlowTexts(), IsSourceSite));
        return leftovers;
    }

    [GeneratedRegex(@"https%3[Aa]%2[Ff]%2[Ff][A-Za-z0-9._~%\-]*")]
    private static partial Regex EncodedUrlRegex();

    // URL-encoded http(s) addresses in the flows of a package whose decoded form is a moving source site (same test as the
    // plain-text leftovers, so a sub-site with its own target is not flagged).
    private static List<Finding> FindEncodedSiteUrls(IEnumerable<(string Name, string Text)> flowTexts, Func<string, bool> isSourceSite)
    {
        var found = new List<Finding>();
        foreach (var (name, text) in flowTexts)
            foreach (Match m in EncodedUrlRegex().Matches(text))
            {
                string decoded;
                try { decoded = Uri.UnescapeDataString(m.Value); }
                catch (UriFormatException) { continue; }
                if (isSourceSite(decoded))
                    found.Add(new Finding(FindingKind.SiteUrl, m.Value, name, "URL-encoded"));
            }
        return found;
    }

    // True when url is base itself or something below it (base + '/', '?', '#', quote...), not base + more name.
    private static bool IsUrlUnder(string url, string baseUrl) =>
        url.StartsWith(baseUrl, StringComparison.OrdinalIgnoreCase)
        && (url.Length == baseUrl.Length || !(char.IsLetterOrDigit(url[baseUrl.Length]) || url[baseUrl.Length] is '_' or '-' or '~'));

    // The heading a category gets in the report. The category strings themselves are keys (they are compared and grouped), so they stay
    // as they are; this only changes how they are shown.
    public static string CategoryTitle(string category) => category switch
    {
        GlobalColumnCategory => Loc.T("Flows_Cat_GlobalColumn"),
        OmittedCategory      => Loc.T("Flows_Cat_Omitted"),
        OmittedQueryCategory => Loc.T("Flows_Cat_OmittedQuery"),
        ValueFormCategory    => Loc.T("Flows_Cat_ValueForm"),
        UnreadableCategory   => Loc.T("Flows_Cat_Unreadable"),
        "Column"             => Loc.T("Flows_Cat_Column"),
        "Column (not renamed: the new name is already used in this step)" => Loc.T("Flows_Cat_NotRenamed"),
        "Site"               => Loc.T("Flows_Cat_Site"),
        "List"               => Loc.T("Flows_Cat_List"),
        "Form"               => Loc.T("Flows_Cat_Form"),
        "Email"              => Loc.T("Flows_Cat_Email"),
        "EmailDomain"        => Loc.T("Flows_Cat_EmailDomain"),
        "Text"               => Loc.T("Flows_Cat_Text"),
        "Tenant"             => Loc.T("Flows_Cat_Tenant"),
        "Tenant (no dashes)" => Loc.T("Flows_Cat_TenantNoDashes"),
        _ => category,
    };

    public static string ToMarkdown(string packageName, List<(string Flow, List<Change> Changes)> results, List<Finding> leftovers)
    {
        var sb = new StringBuilder($"## {packageName}\n\n");
        foreach (var (flow, changes) in results)
        {
            sb.Append($"### {flow}\n\n");
            if (changes.Count == 0) sb.Append("_").Append(Loc.T("Flows_Rep_NoChanges")).Append("_\n\n");
            foreach (var g in changes.GroupBy(c => c.Category))
            {
                sb.Append("**").Append(CategoryTitle(g.Key)).Append("** (").Append(Loc.T("Flows_Rep_Replacements", g.Sum(c => c.Count))).Append(")\n\n");
                foreach (var c in g) sb.Append($"- `{Short(c.From)}` → `{Short(c.To)}` ×{c.Count}\n");
                sb.Append('\n');
                // Warning only: this pass renames matching column names anywhere, so check each one belongs to the list that renamed it.
                if (g.Key == GlobalColumnCategory) sb.Append("⚠ ").Append(Loc.T("Flows_Rep_GlobalColumnWarn")).Append("\n\n");
                if (g.Key == OmittedCategory) sb.Append("⚠ ").Append(Loc.T("Flows_Rep_OmittedWarn")).Append("\n\n");
                if (g.Key == OmittedQueryCategory) sb.Append("⚠ ").Append(Loc.T("Flows_Rep_OmittedQueryWarn")).Append("\n\n");
                if (g.Key == UnreadableCategory) sb.Append("⚠ ").Append(Loc.T("Flows_Rep_UnreadableWarn")).Append("\n\n");
            }
        }
        if (leftovers.Count > 0)
        {
            sb.Append("**").Append(Loc.T("Flows_Rep_StillSource")).Append("**\n\n");
            foreach (var g in leftovers.GroupBy(f => (f.Kind, f.Value)))
                sb.Append($"- {g.Key.Kind}: `{Short(g.Key.Value)}` ×{g.Count()}\n");
            sb.Append('\n');
        }
        return sb.ToString();
    }

    private static string Short(string s) => (s.Length > 110 ? s[..110] + "…" : s).Replace("`", "'").Replace("\n", " ");
}
