using SharePointSmartCopy.Localization;
using System.Collections.ObjectModel;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Kiota.Abstractions;
using Microsoft.Kiota.Abstractions.Authentication;
using Microsoft.Kiota.Http.HttpClientLibrary;
using SharePointSmartCopy.Models;
using SpColumnDef  = SharePointSmartCopy.Models.ColumnDefinition;
using SpColumnMap  = SharePointSmartCopy.Models.ColumnMapping;

namespace SharePointSmartCopy.Services;

// Partial class SharePointService: Lists. The shared fields, constructor and core setup live in SharePointService.cs.
public partial class SharePointService
{
    // ── Custom lists ──────────────────────────────────────────────────────────

    // System list templates to exclude from custom list enumeration.
    private static readonly HashSet<int> _systemListBaseTemplates = [101, 119, 171, 544, 890];

    // Returns non-hidden, non-catalog, non-library lists (Tasks, Calendars, Announcements, etc.). Throws when they cannot be read.
    public async Task<List<(string Id, string Title, int BaseTemplate)>> GetCustomListsAsync(string siteUrl)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists" +
                  "?$filter=Hidden eq false and IsCatalog eq false" +
                  " and BaseTemplate ne 101 and BaseTemplate ne 119" +
                  "&$select=Id,Title,BaseTemplate&$orderby=Title";

        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Get, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            return r;
        }, siteUrl);

        var body = await resp.Content.ReadAsStringAsync();
        // Thrown, not "no lists": an empty answer here made a site copy leave out every list and still report success.
        if (!resp.IsSuccessStatusCode) throw new HttpRequestException($"HTTP {(int)resp.StatusCode}: {Trim(body)}");
        using var doc = JsonDocument.Parse(body);

        var result = new List<(string, string, int)>();
        if (!doc.RootElement.TryGetProperty("value", out var values)) return result;

        foreach (var el in values.EnumerateArray())
        {
            var id       = el.TryGetProperty("Id",           out var ip) ? ip.GetString()  ?? "" : "";
            var title    = el.TryGetProperty("Title",        out var tp) ? tp.GetString()  ?? "" : "";
            var baseTmpl = el.TryGetProperty("BaseTemplate", out var bp) ? bp.GetInt32()        : 0;
            if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(title)) continue;
            if (_systemListBaseTemplates.Contains(baseTmpl)) continue;
            result.Add((id, title, baseTmpl));
        }
        return result;
    }

    // Every non-hidden list and library on a site (catalogs excluded), by title. Unlike the lookups above this throws
    // when SharePoint refuses, so a caller can say why the list is empty.
    public async Task<List<(string Id, string Title)>> GetSiteListsAsync(string siteUrl, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists" +
                  "?$filter=Hidden eq false and IsCatalog eq false&$select=Id,Title&$orderby=Title&$top=5000";
        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Get, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            return r;
        }, siteUrl, cancellationToken: ct);

        var body = await resp.Content.ReadAsStringAsync(ct);
        if (!resp.IsSuccessStatusCode)
            throw new Exception($"Listing the lists on {siteUrl} failed: HTTP {(int)resp.StatusCode}. {(body.Length > 160 ? body[..160] : body)}");

        using var doc = JsonDocument.Parse(body);
        var result = new List<(string, string)>();
        if (!doc.RootElement.TryGetProperty("value", out var values)) return result;
        foreach (var el in values.EnumerateArray())
        {
            var id = el.TryGetProperty("Id", out var ip) ? ip.GetString() ?? "" : "";
            var title = el.TryGetProperty("Title", out var tp) ? tp.GetString() ?? "" : "";
            if (id.Length > 0 && title.Length > 0) result.Add((id, title));
        }
        return result;
    }
    // Returns the list GUID for a list looked up by title, or null if not found.
    public async Task<string?> GetListIdByTitleAsync(string siteUrl, string title, CancellationToken ct = default)
    {
        var encoded = Uri.EscapeDataString(title.Replace("'", "''"));
        var url     = $"{siteUrl.TrimEnd('/')}/_api/web/lists/getbytitle('{encoded}')?$select=Id";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var body = await resp.Content.ReadAsStringAsync();
            using var doc = JsonDocument.Parse(body);
            return doc.RootElement.TryGetProperty("Id", out var ip) ? ip.GetString() : null;
        }
        catch (OperationCanceledException) { throw; }
        catch { return null; }
    }

    // Returns the display title for a list looked up by GUID, or null if not found.
    // Used to re-bind Lookup columns at the target: the source column stores the SOURCE list's
    // GUID, so the equivalent target list is resolved by matching title.
    public async Task<string?> GetListTitleByIdAsync(string siteUrl, string listId, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=Title";
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return null;
            var body = await resp.Content.ReadAsStringAsync();
            using var doc = JsonDocument.Parse(body);
            return doc.RootElement.TryGetProperty("Title", out var tp) ? tp.GetString() : null;
        }
        catch (OperationCanceledException) { throw; }
        catch { return null; }
    }

    // Reads all items from a list with the given custom field names plus Created/Modified.
    // Returns each item as a string-keyed dictionary. Handles pagination automatically.
    public async Task<List<Dictionary<string, object?>>> GetListItemsAsync(
        string siteUrl, string listId,
        IEnumerable<SpColumnDef> customColumns,
        IEnumerable<string>? extraFieldNames = null,
        CancellationToken ct = default,
        // Filled with the internal name of every column SharePoint said does not exist on the list and
        // that was left out of the read so the rest of the list could still be copied.
        List<string>? droppedColumns = null)
    {
        var cols       = customColumns.ToList();
        var extraNames = extraFieldNames?.ToList();
        var colsByName = cols.ToDictionary(c => c.InternalName, StringComparer.OrdinalIgnoreCase);

        // User fields are lookups: $expand them and read {name}/Name (claims login).
        // Lookup fields must ALSO be $expand-ed, projected as {name}/Id + {name}/{ShowField}
        // (see AppendLookupSelect) — selecting a lookup by bare internal name, or as
        // {name}/LookupId, is a 400, which used to abort the read and "copy" zero items.
        string BuildUrl(bool lookupIdOnly)
        {
            // Author/Editor are read as emails so the copy can restore Created By / Modified By.
            var selectParts = new List<string> { "Id", "Title", "Created", "Modified", "Author/EMail", "Author/Name", "Editor/EMail", "Editor/Name" };
            var expandParts = new List<string> { "Author", "Editor" };
            foreach (var c in cols)
            {
                if (SpColumnDef.IsUserType(c.FieldType))
                {
                    selectParts.Add($"{RestFieldName(c.InternalName)}/Name");
                    expandParts.Add(RestFieldName(c.InternalName));
                }
                else if (SpColumnDef.IsLookupType(c.FieldType))
                {
                    AppendLookupSelect(selectParts, expandParts, c, lookupIdOnly);
                }
                else
                {
                    selectParts.Add(RestFieldName(c.InternalName));
                }
            }
            if (extraNames != null)
                selectParts.AddRange(extraNames);

            return $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items" +
                   $"?$select={Uri.EscapeDataString(string.Join(",", selectParts))}" +
                   (expandParts.Count > 0 ? $"&$expand={Uri.EscapeDataString(string.Join(",", expandParts))}" : "") +
                   "&$top=5000";
        }

        var hasLookups   = cols.Any(c => SpColumnDef.IsLookupType(c.FieldType));
        var lookupIdOnly = false;
        var result = new List<Dictionary<string, object?>>();
        string? next = BuildUrl(lookupIdOnly);

        while (next != null)
        {
            ct.ThrowIfCancellationRequested();
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, next);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);

            // A column SharePoint says does not exist (renamed or deleted since it was read, or a name that
            // doesn't match the list's real internal name) used to make this whole read fail, so the list
            // copied nothing. Leave just that column out, say so, and read again. Only acts when the named
            // field is one we asked for; any other 400 falls through to the handling below.
            string? failureBody = null;
            if (!resp.IsSuccessStatusCode)
            {
                failureBody = await resp.Content.ReadAsStringAsync(ct);
                if ((int)resp.StatusCode == 400 && TryExtractMissingFieldName(failureBody) is { } missing)
                {
                    var removed = cols.RemoveAll(c => string.Equals(c.InternalName, missing, StringComparison.OrdinalIgnoreCase)
                                                   || string.Equals(RestFieldName(c.InternalName), missing, StringComparison.OrdinalIgnoreCase))
                                + (extraNames?.RemoveAll(n => string.Equals(n, missing, StringComparison.OrdinalIgnoreCase)) ?? 0);
                    if (removed > 0)
                    {
                        if (droppedColumns != null && !droppedColumns.Contains(missing, StringComparer.OrdinalIgnoreCase))
                            droppedColumns.Add(missing);
                        hasLookups = cols.Any(c => SpColumnDef.IsLookupType(c.FieldType));
                        result.Clear();
                        next = BuildUrl(lookupIdOnly);
                        continue;
                    }
                }
            }

            if (!resp.IsSuccessStatusCode && (int)resp.StatusCode == 400 && hasLookups && !lookupIdOnly)
            {
                // A lookup show field SharePoint won't project: restart reading lookup IDs only
                // (display text then can't be matched at the target and is reported as unresolved,
                // rather than the whole list failing).
                lookupIdOnly = true;
                result.Clear();
                next = BuildUrl(lookupIdOnly);
                continue;
            }

            if (!resp.IsSuccessStatusCode)
            {
                // Never truncate silently: a failed page used to `break`, returning a partial
                // (or empty) list the caller then reported as a successful copy of 0 items.
                var err = failureBody ?? await resp.Content.ReadAsStringAsync(ct);
                throw new HttpRequestException(
                    Loc.T("Svc_Sp_ReadingListItemsFailed", (int)resp.StatusCode, err[..Math.Min(err.Length, 300)]));
            }
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);

            if (doc.RootElement.TryGetProperty("value", out var values))
                foreach (var el in values.EnumerateArray())
                {
                    var item = new Dictionary<string, object?>();
                    foreach (var prop in el.EnumerateObject())
                    {
                        if (prop.Name is "Author" or "Editor" && !colsByName.ContainsKey(prop.Name))
                        {
                            // Some accounts have no email on the site; their claims login is kept as a same-tenant fallback.
                            string? email = null, login = null;
                            if (prop.Value.ValueKind == JsonValueKind.Object)
                            {
                                if (prop.Value.TryGetProperty("EMail", out var em) && em.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(em.GetString()))
                                    email = em.GetString();
                                if (prop.Value.TryGetProperty("Name", out var nm) && nm.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(nm.GetString()))
                                    login = nm.GetString();
                            }
                            item[prop.Name + "Email"] = email ?? login;
                            continue;
                        }
                        // A field whose internal name starts with an underscore comes back as "OData_" + its internal name (see RestFieldName);
                        // it is kept under the internal name, which is what the rest of the copy looks up.
                        var key = prop.Name.StartsWith("OData__", StringComparison.Ordinal) && colsByName.ContainsKey(prop.Name["OData_".Length..])
                            ? prop.Name["OData_".Length..] : prop.Name;
                        item[key] = colsByName.TryGetValue(key, out var col)
                            ? ParseFieldValue(prop.Value, col.FieldType, col.LookupShowField)
                            : ExtractJsonValue(prop.Value);
                    }
                    result.Add(item);
                }

            next = GetNextLink(doc.RootElement);
        }
        return result;
    }

    // Maps each visible content type of the source list (by its ID) to the target list's content type of the same name, so a
    // copied item can be put on the matching type. Names the target lacks are left out. Empty when either list can't be read.
    public async Task<Dictionary<string, (string TargetId, string Name)>> GetContentTypeIdMapAsync(
        string sourceSiteUrl, string sourceListId, string targetSiteUrl, string targetListId, CancellationToken ct = default)
    {
        async Task<List<(string Id, string Name)>> ReadAsync(string site, string list)
        {
            var url = $"{site.TrimEnd('/')}/_api/web/lists('{list}')/contenttypes?$select=Name,StringId,Hidden";
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, site, cancellationToken: ct);
            var result = new List<(string, string)>();
            if (!resp.IsSuccessStatusCode) return result;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            foreach (var e in doc.RootElement.GetProperty("value").EnumerateArray())
            {
                if (e.TryGetProperty("Hidden", out var h) && h.ValueKind == JsonValueKind.True) continue;
                var id = e.TryGetProperty("StringId", out var i) ? i.GetString() : null;
                var name = e.TryGetProperty("Name", out var n) ? n.GetString() : null;
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(name)) result.Add((id, name));
            }
            return result;
        }

        var map = new Dictionary<string, (string TargetId, string Name)>(StringComparer.OrdinalIgnoreCase);
        try
        {
            var target = (await ReadAsync(targetSiteUrl, targetListId))
                .GroupBy(t => t.Name, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First().Id, StringComparer.OrdinalIgnoreCase);
            foreach (var (id, name) in await ReadAsync(sourceSiteUrl, sourceListId))
                if (target.TryGetValue(name, out var tid)) map[id] = (tid, name);
        }
        catch (Exception ex) when (ex is HttpRequestException or JsonException or KeyNotFoundException) { map.Clear(); }
        return map;
    }

    // The title of a list (null when it cannot be read).
    public async Task<string?> GetListTitleAsync(string siteUrl, string listId)
    {
        try
        {
            var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=Title";
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, url);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
            return doc.RootElement.TryGetProperty("Title", out var t) ? t.GetString() : null;
        }
        catch (Exception ex) when (ex is HttpRequestException or JsonException) { return null; }
    }

    // Returns (Id, Title, Modified) for each item in a list — lightweight query used for
    // tree display and for skip / copy-if-newer decisions during list item copies.
    public async Task<List<(string Id, string Title, DateTimeOffset? Modified)>> GetListItemTitlesAsync(
        string siteUrl, string listId, CancellationToken ct = default)
    {
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items" +
                  "?$select=Id,Title,Modified&$top=5000&$orderby=Id";

        var result = new List<(string, string, DateTimeOffset?)>();
        string? next = url;

        while (next != null)
        {
            ct.ThrowIfCancellationRequested();
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, next);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);

            if (!resp.IsSuccessStatusCode)
            {
                // A partial titles list corrupts skip/overwrite matching (existing items would
                // look absent and duplicate) — fail loudly instead.
                var err = await resp.Content.ReadAsStringAsync(ct);
                throw new HttpRequestException(
                    Loc.T("Svc_Sp_ReadingTargetListItems", (int)resp.StatusCode, err[..Math.Min(err.Length, 300)]));
            }
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);

            if (doc.RootElement.TryGetProperty("value", out var values))
                foreach (var el in values.EnumerateArray())
                {
                    var id    = el.TryGetProperty("Id",    out var ip) ? ip.GetInt32().ToString() : string.Empty;
                    var title = el.TryGetProperty("Title", out var tp) && tp.ValueKind == JsonValueKind.String
                                    ? tp.GetString() ?? string.Empty
                                    : string.Empty;
                    DateTimeOffset? modified = el.TryGetProperty("Modified", out var mp) &&
                                               mp.ValueKind == JsonValueKind.String &&
                                               DateTimeOffset.TryParse(mp.GetString(), System.Globalization.CultureInfo.InvariantCulture,
                                                   System.Globalization.DateTimeStyles.None, out var m)
                                                   ? m : null;
                    if (!string.IsNullOrEmpty(id))
                        result.Add((id, title, modified));
                }

            next = GetNextLink(doc.RootElement);
        }
        return result;
    }

    // Creates a list item and optionally back-fills Created/Modified timestamps.
    // Returns (new item ID or null, field-write error or null).
    public async Task<(string? Id, string? FieldError)> CreateListItemAsync(
        string siteUrl, string listId,
        Dictionary<string, object?> fields,
        string? createdDate, string? modifiedDate,
        CancellationToken ct = default, string? createdByEmail = null, string? modifiedByEmail = null)
    {
        ct.ThrowIfCancellationRequested();

        // Person/taxonomy values cannot be set through the plain item POST body — they
        // go through the ValidateUpdateListItem pass below alongside the date back-fill.
        var (simpleFields, complexFields) = SplitComplexFields(fields);

        var createUrl = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items";
        var body      = JsonSerializer.Serialize(simpleFields.ToDictionary(kv => RestFieldName(kv.Key), kv => kv.Value));   // underscore-leading internal names need the OData_ prefix in a REST body

        string? newItemId = null;
        string? skippedFieldsWarning = null;
        using (var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, createUrl);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Content = new StringContent(body, System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct))
        {
            if (!resp.IsSuccessStatusCode)
            {
                var errBody = await resp.Content.ReadAsStringAsync(ct);
                // "Invalid data has been used to update the list item" never names the column. Rather than lose the
                // whole item (an Events item, say, carrying a recurrence or calendar-internal column that SharePoint
                // refuses), create it with its Title and write the other columns one at a time.
                if (IsInvalidFieldDataError(resp.StatusCode, errBody) && simpleFields.Count > 1)
                {
                    (newItemId, skippedFieldsWarning) = await CreateItemFieldByFieldAsync(createUrl, siteUrl, simpleFields, ct);
                    if (newItemId == null)
                        throw new HttpRequestException(Loc.T("Svc_Sp_CreateItemFailed", (int)resp.StatusCode, resp.ReasonPhrase, errBody));
                }
                else
                    throw new HttpRequestException(Loc.T("Svc_Sp_CreateItemFailed", (int)resp.StatusCode, resp.ReasonPhrase, errBody));
            }
            else
            {
                var respBody = await resp.Content.ReadAsStringAsync(ct);
                using var doc = JsonDocument.Parse(respBody);
                newItemId = doc.RootElement.TryGetProperty("Id", out var ip) ? ip.GetRawText() : null;
            }
        }

        if (newItemId == null) return (null, null);
        var fieldError = await ValidateUpdateItemFieldsAsync(siteUrl, listId, newItemId, complexFields, createdDate, modifiedDate, ct,
            await ResolveItemPersonLoginAsync(siteUrl, modifiedByEmail, "editor", ct),
            await ResolveItemPersonLoginAsync(siteUrl, createdByEmail, "author", ct));
        if (skippedFieldsWarning != null)
            fieldError = fieldError == null ? skippedFieldsWarning : $"{skippedFieldsWarning} {fieldError}";
        return (newItemId, fieldError);
    }

    private static bool IsInvalidFieldDataError(System.Net.HttpStatusCode status, string body) =>
        status == System.Net.HttpStatusCode.BadRequest &&
        (body.Contains("-2147024809", StringComparison.Ordinal) || body.Contains("may be read only", StringComparison.OrdinalIgnoreCase));

    // Creates the item from Title alone, then MERGEs every other column separately. A column SharePoint rejects is
    // left out and named in the returned warning; everything else is still written.
    private async Task<(string? Id, string? Warning)> CreateItemFieldByFieldAsync(
        string createUrl, string siteUrl, Dictionary<string, object?> simpleFields, CancellationToken ct)
    {
        var seed = new Dictionary<string, object?>();
        if (simpleFields.TryGetValue("Title", out var title)) seed["Title"] = title;

        string? id;
        using (var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, createUrl);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Content = new StringContent(JsonSerializer.Serialize(seed), System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct))
        {
            if (!resp.IsSuccessStatusCode) return (null, null);
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            id = doc.RootElement.TryGetProperty("Id", out var ip) ? ip.GetRawText() : null;
        }
        if (id == null) return (null, null);

        var itemUrl = $"{createUrl}({id})";
        var rejected = new List<string>();
        foreach (var (name, value) in simpleFields)
        {
            if (name == "Title") continue;
            var one = JsonSerializer.Serialize(new Dictionary<string, object?> { [RestFieldName(name)] = value });
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Post, itemUrl);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                r.Headers.Add("X-HTTP-Method", "MERGE");
                r.Headers.Add("If-Match", "*");
                r.Content = new StringContent(one, System.Text.Encoding.UTF8, "application/json");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) rejected.Add(name);
        }
        return (id, rejected.Count > 0 ? Loc.T("Svc_Sp_ColumnsRejectedOnCreate", string.Join(", ", rejected)) : null);
    }

    // Splits person/taxonomy values (which require ValidateUpdateListItem) from fields
    // that can be written through a plain REST POST/MERGE body.
    private static (Dictionary<string, object?> Simple, List<(string Name, object Value)> Complex)
        SplitComplexFields(Dictionary<string, object?> fields)
    {
        var simple  = new Dictionary<string, object?>();
        var complex = new List<(string, object)>();
        foreach (var (name, value) in fields)
        {
            if (value == null) continue;
            // Lookups are complex too: serializing a LookupFieldValue record into the plain POST
            // body produced JSON SharePoint rejects, failing the item create.
            if (value is PersonFieldValue or TaxonomyFieldValue or LookupFieldValue or HyperlinkFieldValue)
                complex.Add((name, value));
            else
                simple[name] = value;
        }
        return (simple, complex);
    }

    // Maps a source person's email to the target and resolves their login there. Cross-tenant, a person the target
    // does not know is recorded for the report and left out (null) so the dates still land.
    private async Task<string?> ResolveItemPersonLoginAsync(string siteUrl, string? sourceEmail, string role, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(sourceEmail)) return null;
        // No email on file: the value is the source claims login. Across tenants it cannot be mapped, so the person is
        // recorded and left out. Same tenant it is registered on the target site first (a person who never visited it is
        // not in its user list, and naming them would fail the whole write, dates included).
        if (!sourceEmail.Contains('@') || sourceEmail.StartsWith("i:0", StringComparison.Ordinal))
        {
            if (IsCrossTenant) { Unresolved.Record(sourceEmail, sourceEmail, role); return null; }
            if (await EnsureUserAsync(siteUrl, sourceEmail, ct) != null)
                return _ensuredLoginCache.TryGetValue($"{siteUrl}|{sourceEmail}", out var ensured) ? ensured : sourceEmail;
            Unresolved.Record(sourceEmail, sourceEmail, role);
            return null;
        }
        var mapped = Identity.MapEmail(sourceEmail);
        if (string.IsNullOrEmpty(mapped)) return null;
        var login = await ResolveTargetLoginAsync(siteUrl, mapped, ct);
        if (login != null) return login;
        // Not resolvable at the target: leave the person out (and report it) rather than send a login the site rejects.
        Unresolved.Record(sourceEmail, mapped, role);
        return null;
    }

    // Applies complex field values and/or Created/Modified back-fill in one
    // ValidateUpdateListItem call (bNewDocumentUpdate avoids creating a new version).
    // Returns an error string if the write failed, or null on success.
    private async Task<string?> ValidateUpdateItemFieldsAsync(
        string siteUrl, string listId, string itemId,
        List<(string Name, object Value)> complexFields,
        string? createdDate, string? modifiedDate,
        CancellationToken ct = default, string? editorLogin = null, string? authorLogin = null)
    {
        var formValues      = new List<object>();
        var submittedFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var lookupErrors    = new List<string>();

        // Target column defs (cached) supply each lookup column's bound list for ID resolution.
        Dictionary<string, SpColumnDef>? targetColsByName = null;
        if (complexFields.Any(f => f.Value is LookupFieldValue))
        {
            List<SpColumnDef> targetCols;
            try { targetCols = await GetLibraryColumnsAsync(siteUrl, listId); }
            catch { targetCols = []; }
            targetColsByName = targetCols.ToDictionary(c => c.InternalName, StringComparer.OrdinalIgnoreCase);
        }

        foreach (var f in complexFields)
        {
            // Lookups must be submitted as TARGET item IDs, not display text.
            if (f.Value is LookupFieldValue lookup)
            {
                SpColumnDef? tgtCol = null;
                if (targetColsByName == null || !targetColsByName.TryGetValue(f.Name, out tgtCol) ||
                    string.IsNullOrEmpty(tgtCol.LookupListId))
                {
                    lookupErrors.Add(DescribeUnusableLookupTarget(f.Name, tgtCol));
                    continue;
                }
                var formatted = await ResolveLookupFormValueAsync(siteUrl, tgtCol, lookup, f.Name, lookupErrors, ct);
                if (formatted == null) continue;
                formValues.Add(new { FieldName = f.Name, FieldValue = formatted });
                submittedFields.Add(f.Name);
                continue;
            }

            var taxValue = RemapTaxonomyValue(f.Value);
            if (taxValue == null) continue;
            // Cross-tenant: leave out (and record) people who do not exist in the target.
            var checkedValue = await DropUnresolvedPeopleAsync(siteUrl, taxValue, ct);
            if (checkedValue == null) continue;
            formValues.Add(new { FieldName = f.Name, FieldValue = FormatFieldValueForValidate(checkedValue) });
            submittedFields.Add(f.Name);
        }
        var lookupWarning = lookupErrors.Count > 0 ? string.Join(", ", lookupErrors) : null;
        // Created/Modified arrive as the raw REST ISO strings ("…T…Z"). That is the exact format this file
        // documents ValidateUpdateListItem failing to parse (or reading as site-local), so convert them
        // the same way the file/folder paths do (see BuildDateAndPersonFormValuesAsync).
        if (createdDate  != null) { formValues.Add(new { FieldName = "Created",  FieldValue = await ToSiteLocalFormDateAsync(siteUrl, createdDate) });  submittedFields.Add("Created"); }
        if (modifiedDate != null) { formValues.Add(new { FieldName = "Modified", FieldValue = await ToSiteLocalFormDateAsync(siteUrl, modifiedDate) }); submittedFields.Add("Modified"); }
        // Without this the write itself stamps the calling account as the current version's editor.
        if (!string.IsNullOrEmpty(editorLogin))
        {
            formValues.Add(new { FieldName = "Editor", FieldValue = JsonSerializer.Serialize(new[] { new { Key = editorLogin } }) });
            submittedFields.Add("Editor");
        }
        if (!string.IsNullOrEmpty(authorLogin))
        {
            formValues.Add(new { FieldName = "Author", FieldValue = JsonSerializer.Serialize(new[] { new { Key = authorLogin } }) });
            submittedFields.Add("Author");
        }
        if (formValues.Count == 0) return lookupWarning;

        var payload = JsonSerializer.Serialize(new { formValues, bNewDocumentUpdate = true });
        var url     = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemId})/ValidateUpdateListItem()";

        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Content = new StringContent(payload, System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct);

        var body = await resp.Content.ReadAsStringAsync(ct);
        if (!resp.IsSuccessStatusCode)
            return Loc.T("Svc_Sp_FieldWriteFailed", (int)resp.StatusCode, body[..Math.Min(200, body.Length)]);

        // ValidateUpdateListItem reports an entry for every field in the list, including read-only
        // system fields that always carry HasException=true — only surface fields we submitted.
        string? fieldErrors = null;
        try
        {
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("value", out var vals))
            {
                var errors = vals.EnumerateArray()
                    .Where(v => v.TryGetProperty("HasException", out var ex) && ex.GetBoolean())
                    .Select(v => v.TryGetProperty("FieldName", out var fn) ? fn.GetString() ?? "?" : "?")
                    .Where(n => submittedFields.Contains(n))
                    .ToList();
                if (errors.Count > 0)
                    fieldErrors = Loc.T("Svc_Sp_FieldErrorsOn", string.Join(", ", errors));
            }
        }
        catch { }

        return (fieldErrors, lookupWarning) switch
        {
            (null, null)   => null,
            (null, var lw) => lw,
            (var fe, null) => fe,
            var (fe, lw)   => $"{fe} {lw}",
        };
    }

    // Updates an existing list item's fields via MERGE/PATCH and optionally back-fills Created/Modified.
    // Returns a field-write error string if person/taxonomy fields could not be applied, or null on success.
    public async Task<string?> UpdateListItemAsync(
        string siteUrl, string listId, string itemId,
        Dictionary<string, object?> fields,
        string? createdDate, string? modifiedDate,
        CancellationToken ct = default, string? createdByEmail = null, string? modifiedByEmail = null)
    {
        ct.ThrowIfCancellationRequested();

        var (simpleFields, complexFields) = SplitComplexFields(fields);

        var updateUrl = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemId})";
        var body      = JsonSerializer.Serialize(simpleFields.ToDictionary(kv => RestFieldName(kv.Key), kv => kv.Value));   // underscore-leading internal names need the OData_ prefix in a REST body

        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Post, updateUrl);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            r.Headers.Add("X-HTTP-Method", "MERGE");
            r.Headers.Add("If-Match", "*");
            r.Content = new StringContent(body, System.Text.Encoding.UTF8, "application/json");
            return r;
        }, siteUrl, cancellationToken: ct);

        if (!resp.IsSuccessStatusCode)
        {
            var errBody = await resp.Content.ReadAsStringAsync(ct);
            throw new HttpRequestException(Loc.T("Svc_Sp_UpdateItemFailed", (int)resp.StatusCode, resp.ReasonPhrase, errBody));
        }

        return await ValidateUpdateItemFieldsAsync(siteUrl, listId, itemId, complexFields, createdDate, modifiedDate, ct,
            await ResolveItemPersonLoginAsync(siteUrl, modifiedByEmail, "editor", ct),
            await ResolveItemPersonLoginAsync(siteUrl, createdByEmail, "author", ct));
    }

    // ── List item version history ─────────────────────────────────────────────────────────────
    // SharePoint has no call that writes a historical version, so a history is REPLAYED: the item is created from its
    // oldest version, then one update per later version, each carrying that version's values plus its Modified date and
    // editor. Proven on a live tenant: ValidateUpdateListItem with bNewDocumentUpdate=false creates one version per call and
    // keeps the Modified date written in that call (bNewDocumentUpdate=true creates NO version, so it cannot be used here).
    // A plain POST of the item would leave an extra empty first version, so version 1 is created with
    // AddValidateUpdateItemUsingPath, whose folder path must be the list's real root folder.

    private static readonly System.Text.RegularExpressions.Regex IsoUtcDate = new(@"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$");

    public sealed record ListItemVersion(string Label, DateTimeOffset? Modified, string? EditorEmail, Dictionary<string, object?> Fields);

    // Every version of one list item, oldest first. Only simple columns (text, number, choice, yes/no, date) are read per
    // version; people, lookups, taxonomy and hyperlinks are applied once from the current item (CreateListItemWithHistoryAsync).
    public async Task<List<ListItemVersion>> GetListItemVersionsAsync(
        string siteUrl, string listId, string itemId, IEnumerable<SpColumnDef> columns, CancellationToken ct = default)
    {
        var simpleCols = columns.Where(c => !SpColumnDef.IsUserType(c.FieldType) && !SpColumnDef.IsLookupType(c.FieldType)
                                            && !SpColumnDef.IsTaxonomyType(c.FieldType) && c.FieldType != SupportedFieldType.Hyperlink).ToList();
        var url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemId})/versions";
        using var resp = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Get, url);
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            return r;
        }, siteUrl, cancellationToken: ct);
        var body = await resp.Content.ReadAsStringAsync(ct);
        if (!resp.IsSuccessStatusCode)
            throw new HttpRequestException($"HTTP {(int)resp.StatusCode} {body[..Math.Min(body.Length, 200)]}");

        var versions = new List<(double Order, ListItemVersion Version)>();
        using var doc = JsonDocument.Parse(body);
        if (!doc.RootElement.TryGetProperty("value", out var values)) return [];
        foreach (var el in values.EnumerateArray())
        {
            var label = el.TryGetProperty("VersionLabel", out var lp) && lp.ValueKind == JsonValueKind.String ? lp.GetString() ?? "" : "";
            DateTimeOffset? modified = el.TryGetProperty("Modified", out var mp) && mp.ValueKind == JsonValueKind.String &&
                DateTimeOffset.TryParse(mp.GetString(), System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.AssumeUniversal, out var m) ? m : null;

            // The editor arrives as an object (or a string holding one) with an Email.
            string? editor = null;
            if (el.TryGetProperty("Editor", out var ep))
            {
                try
                {
                    var e = ep.ValueKind == JsonValueKind.String ? JsonDocument.Parse(ep.GetString() ?? "null").RootElement : ep;
                    if (e.ValueKind == JsonValueKind.Object && e.TryGetProperty("Email", out var em) && em.ValueKind == JsonValueKind.String)
                        editor = em.GetString();
                }
                catch (JsonException) { }
            }

            var fields = new Dictionary<string, object?>();
            if (el.TryGetProperty("Title", out var tp) && tp.ValueKind == JsonValueKind.String) fields["Title"] = tp.GetString();
            foreach (var col in simpleCols)
                if (el.TryGetProperty(col.InternalName, out var vp) && vp.ValueKind != JsonValueKind.Null)
                {
                    var parsed = ParseFieldValue(vp, col.FieldType, col.LookupShowField);
                    if (parsed != null) fields[col.InternalName] = parsed;
                }

            _ = double.TryParse(label, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var order);
            versions.Add((order, new ListItemVersion(label, modified, editor, fields)));
        }
        return versions.OrderBy(v => v.Order).Select(v => v.Version).ToList();
    }

    // Creates the item and replays its versions (oldest first; `versions` already carry TARGET column names). Returns the new
    // item ID (null when version 1 could not be created, so the caller can fall back to the plain create), a warning for
    // anything that did not apply, and how many versions were written. `finalFields` is the whole current item: its people,
    // lookup, taxonomy and hyperlink values, plus the true Created/Modified, are applied last, in place (no extra version).
    public async Task<(string? Id, string? Warning, int Copied)> CreateListItemWithHistoryAsync(
        string siteUrl, string listId, IReadOnlyList<ListItemVersion> versions,
        Dictionary<string, object?> finalFields, string? createdDate, string? modifiedDate,
        bool preserveMetadata, CancellationToken ct = default, string? createdByEmail = null)
    {
        if (versions.Count == 0) return (null, null, 0);
        var warnings = new List<string>();

        // The list's real root folder (its URL name drops characters the title keeps).
        string? rootUrl = null;
        using (var rf = await SendSharePointRequestAsync(token =>
        {
            var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/rootfolder?$select=ServerRelativeUrl");
            r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
            return r;
        }, siteUrl, cancellationToken: ct))
        {
            if (rf.IsSuccessStatusCode)
            {
                using var rd = JsonDocument.Parse(await rf.Content.ReadAsStringAsync(ct));
                rootUrl = rd.RootElement.TryGetProperty("ServerRelativeUrl", out var su) ? su.GetString() : null;
            }
        }
        if (string.IsNullOrEmpty(rootUrl)) return (null, "list folder not found", 0);

        // Which columns hold numbers: those are written with the site's own decimal separator.
        var targetColumns = (await GetLibraryColumnsAsync(siteUrl, listId, ct: ct)).ToDictionary(c => c.InternalName, StringComparer.OrdinalIgnoreCase);

        string? itemId = null;
        var copied = 0;
        for (var i = 0; i < versions.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            var v = versions[i];
            var entries = new List<(string Name, string Value)>();
            foreach (var (name, value) in v.Fields)
            {
                if (value == null) continue;
                var text = FormatFieldValueForValidate(value);
                // Dates are read as UTC ISO strings; ValidateUpdateListItem rejects those and wants the site-local form.
                if (IsoUtcDate.IsMatch(text)) text = await ToSiteLocalFormDateAsync(siteUrl, text);
                else if (targetColumns.TryGetValue(name, out var numberCol)) text = await ToSiteFormNumberAsync(siteUrl, numberCol, text, ct);
                entries.Add((name, text));
            }
            if (preserveMetadata)
                foreach (var (name, val) in await BuildDateAndPersonFormValuesAsync(
                             siteUrl, v.Modified, i == 0 ? v.Modified : null, i == 0 ? v.EditorEmail : null, v.EditorEmail))
                    // (the helper already returns person fields in the JSON-array shape ValidateUpdateListItem needs)
                    entries.Add((name, val));

            var rejected = new List<string>();
            var skip = false;
            for (var attempt = 0; ; attempt++)
            {
                var submitted  = entries.Select(e => e.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                var formValues = entries.Select(e => new { FieldName = e.Name, FieldValue = e.Value }).ToList();
                string url;
                object payload;
                if (i == 0)
                {
                    url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/AddValidateUpdateItemUsingPath()";
                    payload = new
                    {
                        listItemCreateInfo = new { FolderPath = new { DecodedUrl = rootUrl }, UnderlyingObjectType = 0 },
                        formValues, bNewDocumentUpdate = false,
                    };
                }
                else
                {
                    url = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemId})/ValidateUpdateListItem()";
                    payload = new { formValues, bNewDocumentUpdate = false };
                }
                var json = JsonSerializer.Serialize(payload);
                int status;
                string respBody;
                try
                {
                    using var resp = await SendSharePointRequestAsync(token =>
                    {
                        var r = new HttpRequestMessage(HttpMethod.Post, url);
                        r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                        r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                        r.Content = new StringContent(json, System.Text.Encoding.UTF8, "application/json");
                        return r;
                    }, siteUrl, cancellationToken: ct);
                    status   = (int)resp.StatusCode;
                    respBody = await resp.Content.ReadAsStringAsync(ct);
                }
                catch (HttpRequestException ex)
                {
                    // Once the item exists a network error must not escape: the caller would create it a second time.
                    if (i == 0) return (null, ex.Message, 0);
                    warnings.Add($"version {v.Label}: {ex.Message}");
                    skip = true;
                    break;
                }
                if (status is < 200 or >= 300)
                {
                    if (i == 0) return (null, $"HTTP {status} {respBody[..Math.Min(respBody.Length, 200)]}", 0);
                    warnings.Add($"version {v.Label}: HTTP {status}");
                    skip = true;
                    break;
                }

                var bad = new List<string>();
                string? newId = null;
                try
                {
                    using var rd = JsonDocument.Parse(respBody);
                    if (rd.RootElement.TryGetProperty("value", out var results))
                        foreach (var entry in results.EnumerateArray())
                        {
                            var fn = entry.TryGetProperty("FieldName", out var fnp) ? fnp.GetString() ?? "" : "";
                            if (i == 0 && fn == "Id" && entry.TryGetProperty("FieldValue", out var fvp)) newId = fvp.GetString();
                            if (entry.TryGetProperty("HasException", out var hx) && hx.GetBoolean() && submitted.Contains(fn)) bad.Add(fn);
                        }
                }
                catch (JsonException) { }

                if (i == 0)
                {
                    // A rejected column makes the service save nothing (item id 0): try once more without it.
                    if (string.IsNullOrEmpty(newId) || newId == "0")
                    {
                        if (bad.Count > 0 && attempt == 0)
                        {
                            entries.RemoveAll(e => bad.Contains(e.Name, StringComparer.OrdinalIgnoreCase));
                            rejected.AddRange(bad);
                            continue;
                        }
                        return (null, bad.Count > 0 ? $"fields rejected: {string.Join(", ", bad)}" : "the new item's ID was not returned", 0);
                    }
                    itemId = newId;
                }
                rejected.AddRange(bad);
                break;
            }
            if (skip) continue;
            copied++;
            if (rejected.Count > 0) warnings.Add($"version {v.Label}: {string.Join(", ", rejected.Distinct())}");
        }

        // The final pass would otherwise re-stamp the current version with the calling account, so carry the last version's editor.
        string? lastEditorLogin = null;
        var lastEditor = Identity.MapEmail(versions[^1].EditorEmail);
        if (preserveMetadata && !string.IsNullOrEmpty(lastEditor))
            lastEditorLogin = await ResolveTargetLoginAsync(siteUrl, lastEditor, ct);

        var (_, complex) = SplitComplexFields(finalFields);
        var finalError = await ValidateUpdateItemFieldsAsync(siteUrl, listId, itemId!, complex,
            preserveMetadata ? createdDate : null, preserveMetadata ? modifiedDate : null, ct, lastEditorLogin,
            preserveMetadata ? await ResolveItemPersonLoginAsync(siteUrl, createdByEmail, "author", ct) : null);
        if (finalError != null) warnings.Add(finalError);
        return (itemId, warnings.Count > 0 ? string.Join("; ", warnings) : null, copied);
    }

    private static object? ExtractJsonValue(JsonElement el) => el.ValueKind switch
    {
        JsonValueKind.String  => el.GetString(),
        JsonValueKind.Number  => el.TryGetInt64(out var l) ? (object?)l : el.GetDouble(),
        JsonValueKind.True    => true,
        JsonValueKind.False   => false,
        JsonValueKind.Null    => null,
        _                     => null,
    };

    // Reads ID + HasUniqueRoleAssignments for all items in a library/list in one paginated request.
    // Returns a dictionary keyed by "{listId}:{itemId}" (see PermissionFlagKey), value =
    // hasUniquePermissions. The composite key lets flags from multiple source libraries
    // be merged into one dictionary without item-ID collisions.
    public async Task<Dictionary<string, bool>> BulkReadPermissionFlagsAsync(
        string siteUrl, string listId, CancellationToken ct = default)
    {
        var result  = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        string? next = $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items" +
                       "?$select=Id,HasUniqueRoleAssignments&$top=5000";
        while (next != null)
        {
            ct.ThrowIfCancellationRequested();
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, next);
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode)
            {
                // Never truncate silently: a failed page used to `break` and return the PARTIAL
                // dictionary built so far. A missing key reads identically to "no unique
                // permissions" at every call site (`if (!permissionFlags.TryGetValue(...) || !hu)
                // return;`), so every item past the failed page silently copied with inherited
                // permissions and no row was ever logged. All four call sites already wrap this in
                // a try/catch ("that library's permissions are skipped"), so throwing here just
                // routes a genuine failure to the existing, visible skip path instead of an
                // indistinguishable partial success.
                var err = await resp.Content.ReadAsStringAsync(ct);
                throw new HttpRequestException(
                    Loc.T("Svc_Sp_ReadingPermissionFlagsFailed", (int)resp.StatusCode, err[..Math.Min(err.Length, 300)]));
            }
            var body = await resp.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("value", out var vals))
                foreach (var el in vals.EnumerateArray())
                {
                    var id      = el.TryGetProperty("Id",                    out var ip) ? ip.GetInt32().ToString() : null;
                    var unique  = el.TryGetProperty("HasUniqueRoleAssignments", out var up) && up.GetBoolean();
                    if (id != null) result[PermissionFlagKey(listId, id)] = unique;
                }
            next = GetNextLink(doc.RootElement);
        }
        return result;
    }

    // Composite key for permission-flag dictionaries. GUID braces are stripped so keys
    // match whether the list ID came from SP REST or Graph sharepointIds.
    public static string PermissionFlagKey(string listId, string itemId) =>
        $"{listId.Trim('{', '}')}:{itemId}";

}
