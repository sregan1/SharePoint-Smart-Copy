using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;

namespace SharePointSmartCopy.Services;

// One row of the pre-migration assessment: a list or library of a source site and what could get in the way of copying it.
public sealed record AssessmentRow(
    string Site, string List, bool IsLibrary, int Items, bool OverThreshold,
    bool HasUniquePermissions, bool Versioning, bool MinorVersions, bool ContentApproval, bool RequireCheckout,
    int LookupColumns, int ManagedMetadataColumns, string UnsupportedColumns, string Error = "");

// Partial class SharePointService: assessment. Reads, never writes.
public partial class SharePointService
{
    // The 5,000-item list view threshold: filters on unindexed columns (lookup resolution, some queries) fail above it.
    public const int ListViewThreshold = 5000;

    // Walks the visible lists and libraries of a site and reports the things that matter before a copy: how big, what versioning and
    // approval settings the target must match, whether the list has its own permissions, lookup and managed-metadata columns (they need the
    // target list / term store), and columns of a type this app cannot recreate. A list that cannot be read becomes a row with an Error.
    public async Task<List<AssessmentRow>> AssessSiteAsync(string siteUrl, CancellationToken ct = default)
    {
        var rows = new List<AssessmentRow>();
        var site = siteUrl.TrimEnd('/');
        string? next = $"{site}/_api/web/lists?$select=Id,Title,BaseTemplate,ItemCount,Hidden,HasUniqueRoleAssignments,EnableVersioning,EnableMinorVersions," +
                       "EnableModeration,ForceCheckout&$top=200";
        var lists = new List<JsonElement>();
        var docs = new List<JsonDocument>();
        try
        {
            while (next != null)
            {
                ct.ThrowIfCancellationRequested();
                var url = next;
                using var resp = await SendSharePointRequestAsync(token =>
                {
                    var r = new HttpRequestMessage(HttpMethod.Get, url);
                    r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                    return r;
                }, siteUrl, cancellationToken: ct);
                var body = await resp.Content.ReadAsStringAsync(ct);
                if (!resp.IsSuccessStatusCode)
                    return [new AssessmentRow(site, "(site)", false, 0, false, false, false, false, false, false, 0, 0, "", $"HTTP {(int)resp.StatusCode}")];
                var doc = JsonDocument.Parse(body);
                docs.Add(doc);
                foreach (var l in doc.RootElement.GetProperty("value").EnumerateArray()) lists.Add(l);
                next = doc.RootElement.TryGetProperty("odata.nextLink", out var nl) && nl.ValueKind == JsonValueKind.String ? nl.GetString()
                     : doc.RootElement.TryGetProperty("@odata.nextLink", out var nl2) && nl2.ValueKind == JsonValueKind.String ? nl2.GetString() : null;
            }

            foreach (var l in lists)
            {
                ct.ThrowIfCancellationRequested();
                if (l.TryGetProperty("Hidden", out var hid) && hid.ValueKind == JsonValueKind.True) continue;
                var title = l.GetProperty("Title").GetString() ?? "";
                var id = l.GetProperty("Id").GetString() ?? "";
                var template = l.TryGetProperty("BaseTemplate", out var bt) ? bt.GetInt32() : 0;
                var items = l.TryGetProperty("ItemCount", out var ic) ? ic.GetInt32() : 0;
                bool Flag(string name) => l.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.True;

                int lookups = 0, taxonomy = 0; var unsupported = new List<string>(); var error = "";
                try
                {
                    var fieldsUrl = $"{site}/_api/web/lists('{id}')/fields?$filter=Hidden eq false and ReadOnlyField eq false and FromBaseType eq false" +
                                    "&$select=InternalName,Title,FieldTypeKind,TypeAsString";
                    using var fr = await SendSharePointRequestAsync(token =>
                    {
                        var r = new HttpRequestMessage(HttpMethod.Get, fieldsUrl);
                        r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                        r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                        return r;
                    }, siteUrl, cancellationToken: ct);
                    var fbody = await fr.Content.ReadAsStringAsync(ct);
                    if (fr.IsSuccessStatusCode)
                    {
                        using var fdoc = JsonDocument.Parse(fbody);
                        foreach (var f in fdoc.RootElement.GetProperty("value").EnumerateArray())
                        {
                            var kind = f.TryGetProperty("FieldTypeKind", out var k) ? k.GetInt32() : 0;
                            var typeName = f.TryGetProperty("TypeAsString", out var t) ? t.GetString() : null;
                            var resolved = ResolveFieldType(kind, typeName);
                            if (resolved is Models.SupportedFieldType.Lookup or Models.SupportedFieldType.LookupMulti) lookups++;
                            else if (resolved is Models.SupportedFieldType.Taxonomy or Models.SupportedFieldType.TaxonomyMulti) taxonomy++;
                            else if (resolved is null)
                            {
                                // Site Pages (template 119) keeps a page's content in HTML-typed system fields (Authoring Canvas Content, Page Layout
                                // Content). The page copy carries a page's content itself, so nothing is lost: not worth a warning on every site.
                                if (template == 119 && string.Equals(typeName, "HTML", StringComparison.OrdinalIgnoreCase)) continue;
                                unsupported.Add($"{f.GetProperty("Title").GetString()} ({typeName})");
                            }
                        }
                    }
                    else error = $"columns: HTTP {(int)fr.StatusCode}";
                }
                catch (Exception ex) when (ex is not OperationCanceledException) { error = "columns: " + ex.Message; }

                rows.Add(new AssessmentRow(site, title, template == 101, items, items > ListViewThreshold,
                    Flag("HasUniqueRoleAssignments"), Flag("EnableVersioning"), Flag("EnableMinorVersions"), Flag("EnableModeration"), Flag("ForceCheckout"),
                    lookups, taxonomy, string.Join("; ", unsupported), error));
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            rows.Add(new AssessmentRow(site, "(site)", false, 0, false, false, false, false, false, false, 0, 0, "", ex.Message));
        }
        finally { foreach (var d in docs) d.Dispose(); }
        return rows;
    }
}
