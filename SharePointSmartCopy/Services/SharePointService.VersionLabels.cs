using SharePointSmartCopy.Localization;
using System.Collections.Concurrent;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace SharePointSmartCopy.Services;

// "Keep version labels": writing Editor/Modified on a PUBLISHED file (1.0) in a library with minor versions makes SharePoint save a new
// minor version (1.1). With minor versions turned off for that one write the file stays at 1.0. A draft (0.2) has to be written with
// minor versions ON (with them off the write publishes it). So the stamps of published files and of drafts never run in the same library
// at the same time: this gate switches the library setting off while published-file stamps run, and back on once the library has been
// idle for a moment (a draft waiting its turn switches it back at once). The off state is written to a small file so a crash cannot leave
// a library in major-only mode: RestorePendingMinorVersionsAsync turns it back on at the next run, and FlushVersionLabelGatesAsync at the
// end of a run. The draft limit and draft visibility are read first and sent again when minor versions are turned back on.
// Copies running at the same time on this PC follow the same rule for a library they share: see LibraryModeLock.
public partial class SharePointService
{
    // Set from the "Keep version labels" copy option. Off = stamps run as they always did.
    public bool KeepVersionLabels { get; set; }

    private sealed class VersionGate
    {
        public readonly SemaphoreSlim Mutex = new(1, 1);
        public int Active;
        public bool Off;
        public bool? MinorEnabled;       // null = not read yet
        public bool Moderated;           // content approval is on: switching minor versions off makes a write create a NEW major version that needs approval
        public int? DraftLimit;          // MajorWithMinorVersionsLimit, sent again on restore
        public int? DraftVisibility;     // DraftVersionVisibility, sent again on restore
        public bool Denied;              // the setting cannot be changed here (no permission, or it kept failing): stamp as before
        public int FailedToggles;
        public int WaitingForOff, WaitingForOn;   // writers waiting for the other mode, so a stream of one kind cannot starve the other
        public bool RestoreScheduled;
        public LibraryModeLock.Hold? OffHold;   // held while Off: other copies on this PC then write no draft here and do not turn minor versions on
        public LibraryModeLock.Hold? OnHold;    // held while drafts are written
        public bool Abandoned;           // replaced at the start of a new run: its background restore stops
    }
    // Libraries whose minor versions were switched off at least once in this run (for the note at the end of the run).
    private readonly ConcurrentDictionary<string, byte> _switchedLibraries = new();
    public int TakeSwitchedLibraryCount() { var n = _switchedLibraries.Count; _switchedLibraries.Clear(); return n; }

    private readonly ConcurrentDictionary<string, VersionGate> _versionGates = new(StringComparer.OrdinalIgnoreCase);

    private static readonly string PendingRestorePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "pending-minor-versions.json");
    private static readonly object PendingLock = new();
    private sealed record PendingRestore(string SiteUrl, string ListId, int? Limit = null, int? Visibility = null);

    private static List<PendingRestore> ReadPending()
    {
        lock (PendingLock)
        {
            using var turn = PendingTurn();
            try { return File.Exists(PendingRestorePath) ? JsonSerializer.Deserialize<List<PendingRestore>>(File.ReadAllText(PendingRestorePath)) ?? [] : []; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return []; }
        }
    }

    // Copies running at the same time share the pending file: one at a time reads or changes it, or an entry would be lost.
    private static FileStream? PendingTurn()
    {
        for (var i = 0; i < 100; i++)
        {
            try { Directory.CreateDirectory(Path.GetDirectoryName(PendingRestorePath)!); return new FileStream(PendingRestorePath + ".lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException) { Thread.Sleep(20); }
            catch (UnauthorizedAccessException) { return null; }
        }
        return null;
    }

    private static void SavePending(string siteUrl, string listId, bool add, int? limit = null, int? visibility = null)
    {
        lock (PendingLock)
        {
            using var turn = PendingTurn();
            try
            {
                var list = File.Exists(PendingRestorePath)
                    ? JsonSerializer.Deserialize<List<PendingRestore>>(File.ReadAllText(PendingRestorePath)) ?? []
                    : [];
                list.RemoveAll(p => p.SiteUrl.Equals(siteUrl, StringComparison.OrdinalIgnoreCase) && p.ListId.Equals(listId, StringComparison.OrdinalIgnoreCase));
                if (add) list.Add(new PendingRestore(siteUrl, listId, limit, visibility));
                Directory.CreateDirectory(Path.GetDirectoryName(PendingRestorePath)!);
                if (list.Count == 0) File.Delete(PendingRestorePath);
                else File.WriteAllText(PendingRestorePath, JsonSerializer.Serialize(list));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { }
        }
    }

    // Turns minor versions back on for any library an earlier run left switched off (a crash or a kill). Cheap when nothing is pending.
    public async Task RestorePendingMinorVersionsAsync()
    {
        // A new run starts from the real library settings: what an earlier run believed (a library it left switched off) is forgotten here
        // and the pending file below is the record of what still needs restoring.
        foreach (var g in _versionGates.Values)
        {
            await g.Mutex.WaitAsync();
            try { g.Abandoned = true; g.OffHold?.Dispose(); g.OnHold?.Dispose(); g.OffHold = g.OnHold = null; }
            finally { g.Mutex.Release(); }
        }
        _versionGates.Clear();
        foreach (var p in ReadPending())
        {
            // Another copy that is running now switched it off and still needs it that way: it turns it back on itself.
            using var noDrafts = await LibraryModeLock.KeepDraftsOutAsync(p.SiteUrl, p.ListId);
            using var last = noDrafts == null ? null : await LibraryModeLock.LastOneOffAsync(p.SiteUrl, p.ListId);
            if (last == null) continue;
            var (ok, denied, gone) = await ToggleMinorVersionsAsync(p.SiteUrl, p.ListId, true, p.Limit, p.Visibility);
            if (ok || denied || gone) SavePending(p.SiteUrl, p.ListId, false);   // restored, or never can be (deleted library, no permission)
        }
    }

    // Turns EnableMinorVersions on or off, trying a few times (a throttled or timed-out write is not the same as "not allowed").
    // Denied = the account may not change the setting (401/403): the caller stops trying for this library.
    private async Task<(bool Ok, bool Denied, bool Gone)> ToggleMinorVersionsAsync(string siteUrl, string listId, bool on, int? limit = null, int? visibility = null)
    {
        var body = new StringBuilder(on ? "{\"EnableMinorVersions\":true" : "{\"EnableMinorVersions\":false");
        if (on && limit is > 0) body.Append(",\"MajorWithMinorVersionsLimit\":").Append(limit);
        if (on && visibility is >= 0) body.Append(",\"DraftVersionVisibility\":").Append(visibility);
        body.Append('}');
        for (var attempt = 1; attempt <= 3; attempt++)
        {
            try
            {
                using var resp = await SendSharePointRequestAsync(token =>
                {
                    var r = new HttpRequestMessage(HttpMethod.Post, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')");
                    r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                    r.Headers.Add("X-HTTP-Method", "MERGE");
                    r.Headers.Add("IF-MATCH", "*");
                    r.Content = new StringContent(body.ToString(), Encoding.UTF8, "application/json");
                    return r;
                }, siteUrl);
                if (resp.IsSuccessStatusCode) return (true, false, false);
                if (resp.StatusCode is System.Net.HttpStatusCode.Unauthorized or System.Net.HttpStatusCode.Forbidden) return (false, true, false);
                if (resp.StatusCode is System.Net.HttpStatusCode.NotFound or System.Net.HttpStatusCode.BadRequest) return (false, false, true);
            }
            catch (Exception) { }
            if (attempt < 3) await Task.Delay(500 * attempt);
        }
        return (false, false, false);
    }

    // Content approval: a library that uses it needs each file's source approval status carried over (the import marks everything approved otherwise).
    private readonly ConcurrentDictionary<string, bool> _moderatedByList = new(StringComparer.OrdinalIgnoreCase);

    public async Task<bool> IsModeratedAsync(string siteUrl, string listId)
    {
        var key = $"{siteUrl.TrimEnd('/')}|{listId}";
        if (_moderatedByList.TryGetValue(key, out var cached)) return cached;
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=EnableModeration");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);
            if (!resp.IsSuccessStatusCode) return false;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
            var on = doc.RootElement.TryGetProperty("EnableModeration", out var e) && e.ValueKind == JsonValueKind.True;
            if (on) _moderatedByList[key] = on;   // only "on" is remembered: a structure copy turns it on at the end of the run
            return on;
        }
        catch (Exception) { return false; }
    }

    // When the source library uses content approval, reads the source item's approval status and comment into the metadata (one REST call per
    // file, only in that case). Never throws: without it the file arrives as before (approved).
    public async Task LoadModerationAsync(string srcDriveId, string srcItemId, string tgtDriveId, string tgtParentItemId, SharePointSmartCopy.Models.FileMetadata metadata, CancellationToken ct = default)
    {
        try
        {
            // The SOURCE library decides: a structure copy turns content approval on at the target only at the end of the run, so the target
            // does not use it yet while the files are copied.
            var src = await GetSharePointIdsAsync(srcDriveId, srcItemId, ct);
            if (src == null || !await IsModeratedAsync(src.Value.siteUrl, src.Value.listId)) return;
            var siteUrl = src.Value.siteUrl;
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{src.Value.listId}')/items({src.Value.listItemId})?$select=OData__ModerationStatus,OData__ModerationComments");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!resp.IsSuccessStatusCode) return;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
            var root = doc.RootElement;
            if (root.TryGetProperty("OData__ModerationStatus", out var st) && st.ValueKind == JsonValueKind.Number && st.TryGetInt32(out var status)) metadata.ModerationStatus = status;
            if (root.TryGetProperty("OData__ModerationComments", out var c) && c.ValueKind == JsonValueKind.String) metadata.ModerationComments = c.GetString();
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception) { /* the file arrives approved, as before */ }
    }

    // Approval statuses that could not be put on a copied file yet because the target library does not use content approval yet (a structure copy
    // turns it on after the content is copied): written by FlushModerationAsync, which LibraryCopyService.ApplyPendingSettingsAsync calls.
    private static readonly ConcurrentQueue<(string SiteUrl, string ListId, string Path, int Status, string? Comments)> _pendingModeration = new();

    public void QueueModeration(string siteUrl, string listId, string serverRelativeUrl, int status, string? comments)
        => _pendingModeration.Enqueue((siteUrl, listId, serverRelativeUrl, status, comments));

    public void ClearPendingModeration() => _pendingModeration.Clear();

    public async Task<List<string>> FlushModerationAsync(CancellationToken ct = default)
    {
        var notes = new List<string>();
        var failures = 0;
        var waiting = new List<(string SiteUrl, string ListId, string Path, int Status, string? Comments)>();
        while (_pendingModeration.TryDequeue(out var next)) waiting.Add(next);
        await Parallel.ForEachAsync(waiting, new ParallelOptions { MaxDegreeOfParallelism = 6, CancellationToken = ct }, async (p, token) =>
        {
            var err = await SetModerationByPathAsync(p.SiteUrl, p.ListId, p.Path, p.Status, p.Comments, token);
            if (err == null) return;
            lock (notes) if (++failures <= 3) notes.Add($"{p.Path}: {err}");
        });
        if (failures > 3) notes.Add($"… and {failures - 3} more files whose approval status could not be set");
        return notes;
    }

    // Puts a content-approval status (1 rejected, 2 pending) and the approver's comment on a copied file. A system update: no new version.
    public async Task<string?> SetModerationByPathAsync(string siteUrl, string listId, string serverRelativeUrl, int status, string? comments, CancellationToken ct = default)
    {
        try
        {
            using var idResp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/GetFileByServerRelativePath({ServerRelativePathArg(serverRelativeUrl)})/ListItemAllFields?{ServerRelativePathAliasQuery(serverRelativeUrl)}&$select=Id");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl, cancellationToken: ct);
            if (!idResp.IsSuccessStatusCode) return $"Approval status: could not find the item (HTTP {(int)idResp.StatusCode})";
            using var idDoc = JsonDocument.Parse(await idResp.Content.ReadAsStringAsync(ct));
            if (!idDoc.RootElement.TryGetProperty("Id", out var idEl)) return null;

            var values = new List<object> { new { FieldName = "_ModerationStatus", FieldValue = status.ToString() } };
            if (!string.IsNullOrEmpty(comments)) values.Add(new { FieldName = "_ModerationComments", FieldValue = comments });
            var payload = JsonSerializer.Serialize(new { formValues = values, bNewDocumentUpdate = false });
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Post, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({idEl.GetInt32()})/ValidateUpdateListItem");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                r.Content = new StringContent(payload, Encoding.UTF8, "application/json");
                return r;
            }, siteUrl, cancellationToken: ct);
            var body = await resp.Content.ReadAsStringAsync(ct);
            if (!resp.IsSuccessStatusCode) return $"Approval status: HTTP {(int)resp.StatusCode} — {body[..Math.Min(body.Length, 300)]}";
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("value", out var arr))
                foreach (var el in arr.EnumerateArray())
                    if (el.TryGetProperty("HasException", out var he) && he.ValueKind == JsonValueKind.True &&
                        el.TryGetProperty("FieldName", out var fn) && fn.GetString() is "_ModerationStatus" or "_ModerationComments")
                        return $"Approval status: {fn.GetString()} refused — {(el.TryGetProperty("ErrorMessage", out var em) ? em.GetString() : "")}";
            return null;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex) when (ex is HttpRequestException or JsonException) { return "Approval status: " + ex.Message; }
    }

    // The library's versioning settings; null when they cannot be read (the answer is not cached, the next stamp asks again).
    private async Task<(bool MinorEnabled, int? Limit, int? Visibility, bool Moderated)?> ReadVersioningAsync(string siteUrl, string listId)
    {
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=EnableMinorVersions,MajorWithMinorVersionsLimit,DraftVersionVisibility,EnableModeration");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
            var root = doc.RootElement;
            if (!root.TryGetProperty("EnableMinorVersions", out var e)) return null;
            int? Int(string name) => root.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out var n) ? n : null;
            return (e.ValueKind == JsonValueKind.True, Int("MajorWithMinorVersionsLimit"), Int("DraftVersionVisibility"),
                root.TryGetProperty("EnableModeration", out var mod) && mod.ValueKind == JsonValueKind.True);
        }
        catch (Exception) { return null; }
    }

    // true = published file (no minor version), false = draft, null = not a file (folder, Document Set) or unreadable.
    private async Task<bool?> IsPublishedFileAsync(string siteUrl, string listId, int itemNo)
    {
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')/items({itemNo})/File?$select=MinorVersion");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
            return doc.RootElement.TryGetProperty("MinorVersion", out var m) && m.TryGetInt32(out var minor) ? minor == 0 : null;
        }
        catch (Exception) { return null; }
    }

    // This run no longer needs minor versions off (called under gate.Mutex): turns them back on, unless another copy on this PC still needs them
    // off. The last one turns them on. Ok = done with it; Gone = the library no longer exists.
    private async Task<(bool Ok, bool Gone)> LeaveOffAsync(string siteUrl, string listId, VersionGate gate)
    {
        using var noDrafts = await LibraryModeLock.KeepDraftsOutAsync(siteUrl, listId);
        if (noDrafts == null) return (false, false);
        gate.OffHold?.Dispose();
        gate.OffHold = null;
        var last = await LibraryModeLock.LastOneOffAsync(siteUrl, listId);
        if (last == null) { gate.Off = false; return (true, false); }
        var (ok, _, gone) = await ToggleMinorVersionsAsync(siteUrl, listId, true, gate.DraftLimit, gate.DraftVisibility);
        if (!ok && !gone) { gate.OffHold = last; return (false, false); }   // still switched off: keep other copies' drafts out until a later try works
        if (ok) { gate.Off = false; SavePending(siteUrl, listId, false); }
        last.Dispose();
        return (ok, gone);
    }

    // Once the library has had no published-file stamp running for a moment, turn minor versions back on (the window in which other
    // people's saves become major versions stays short, without one off/on pair per file). A failed restore is tried again a few times.
    private void ScheduleVersionRestore(string siteUrl, string listId, VersionGate gate)
    {
        if (gate.RestoreScheduled) return;   // called under gate.Mutex; the flag is only changed under it
        gate.RestoreScheduled = true;
        _ = Task.Run(async () =>
        {
            var delay = 2000;
            while (true)
            {
                await Task.Delay(delay);
                await gate.Mutex.WaitAsync();
                try
                {
                    if (!gate.Off || gate.Active > 0 || gate.Abandoned) { gate.RestoreScheduled = false; return; }
                    var (ok, gone) = await LeaveOffAsync(siteUrl, listId, gate);
                    if (ok || gone)
                    {
                        gate.Off = false;
                        gate.RestoreScheduled = false;
                        return;
                    }
                }
                catch (Exception) { }
                finally { gate.Mutex.Release(); }
                delay = Math.Min(delay * 2, 60_000);   // keep trying (throttling passes); the run-end flush also tries
            }
        });
    }

    // At the end of a run: turns minor versions back on for any library still switched off. Returns the addresses of the libraries that
    // could not be restored (they stay in the pending file for the next run), or empty.
    public async Task<List<string>> FlushVersionLabelGatesAsync()
    {
        var failed = new List<string>();
        foreach (var (key, gate) in _versionGates)
        {
            var parts = key.Split('|');
            await gate.Mutex.WaitAsync();
            try
            {
                if (!gate.Off || gate.Active > 0) continue;
                var (ok, gone) = await LeaveOffAsync(parts[0], parts[1], gate);
                if (ok) { }
                else if (gone) { gate.Off = false; SavePending(parts[0], parts[1], false); }
                else failed.Add(parts[0]);
            }
            finally { gate.Mutex.Release(); }
        }
        return failed;
    }

    // Runs a stamp (a write of Editor/Modified) so it does not bump a published file's version. No effect unless KeepVersionLabels is on,
    // the library has minor versions, and the item is a file.
    internal async Task<string?> WithVersionLabelKeptAsync(string siteUrl, string listId, int itemNo, Func<Task<string?>> write)
    {
        if (!KeepVersionLabels) return await write();
        var key = $"{siteUrl.TrimEnd('/')}|{listId}";
        var gate = _versionGates.GetOrAdd(key, _ => new VersionGate());

        // The library's settings are read once, under the gate, and never while the setting is switched off (it would read false).
        await gate.Mutex.WaitAsync();
        try
        {
            for (var i = 0; i < 10 && gate.MinorEnabled == null && !gate.Off; i++)
            {
                using var on = await LibraryModeLock.EnterOnAsync(siteUrl, listId);
                if (on == null)
                {
                    // another copy has it switched off: what the setting really is, is in the note it left for the restore
                    if (ReadPending().FirstOrDefault(p => p.SiteUrl.TrimEnd('/').Equals(siteUrl.TrimEnd('/'), StringComparison.OrdinalIgnoreCase) && p.ListId.Equals(listId, StringComparison.OrdinalIgnoreCase)) is { } theirs)
                        (gate.MinorEnabled, gate.DraftLimit, gate.DraftVisibility) = (true, theirs.Limit, theirs.Visibility);
                    else await Task.Delay(500);
                    continue;
                }
                if (await ReadVersioningAsync(siteUrl, listId) is { } v) { gate.MinorEnabled = v.MinorEnabled; gate.DraftLimit = v.Limit; gate.DraftVisibility = v.Visibility; gate.Moderated = v.Moderated; }
                break;
            }
        }
        finally { gate.Mutex.Release(); }
        if (gate.MinorEnabled != true || gate.Denied || gate.Moderated) return await write();   // a moderated library is left as it is: turning minor versions off there turns every approved file into a new pending major version
        // (MinorEnabled null = not read yet: this stamp goes ahead, the next asks again)

        var published = await IsPublishedFileAsync(siteUrl, listId, itemNo);
        if (published == null) return await write();
        var wantOff = published.Value;

        // enter: wait until the library is in the mode this write needs (writes of the same kind share it; a writer of the other kind that
        // is waiting closes the door to new ones, so each kind gets its turn)
        var counted = false;
        var deadline = DateTime.UtcNow.AddMinutes(2);
        while (true)
        {
            var entered = false;
            var ungated = false;
            var givingUp = false;
            await gate.Mutex.WaitAsync();
            try
            {
                // Denied is only ever set while the library is in its normal mode (turning it OFF was refused), so writing ungated is safe.
                if (gate.Denied && !gate.Off) ungated = true;
                else
                {
                    var oppositeWaiting = wantOff ? gate.WaitingForOn : gate.WaitingForOff;
                    if (gate.Active == 0 || (gate.Off == wantOff && oppositeWaiting == 0))
                    {
                        if (gate.Active == 0 && gate.Off != wantOff)
                        {
                            if (wantOff && (gate.OffHold = await LibraryModeLock.EnterOffAsync(siteUrl, listId)) == null)
                            {
                                // another copy is writing drafts here: wait for it, but not forever (a published file is safe either way, only its version may change)
                                if (DateTime.UtcNow > deadline) ungated = true;
                            }
                            else if (wantOff)
                            {
                                SavePending(siteUrl, listId, true, gate.DraftLimit, gate.DraftVisibility);
                                var (ok, denied, _) = await ToggleMinorVersionsAsync(siteUrl, listId, false);
                                if (ok) { gate.Off = true; _switchedLibraries.TryAdd(siteUrl.TrimEnd('/') + " " + listId, 0); }
                                else
                                {
                                    // the library is still in its normal mode: this published file is stamped as before (its version may change)
                                    gate.OffHold?.Dispose();
                                    gate.OffHold = null;
                                    using (var last = await LibraryModeLock.LastOneOffAsync(siteUrl, listId))
                                        if (last != null) SavePending(siteUrl, listId, false);   // else another copy has it switched off and needs the note
                                    ungated = true;
                                    if (denied || ++gate.FailedToggles >= 3) gate.Denied = true;
                                }
                            }
                            else await LeaveOffAsync(siteUrl, listId, gate);
                            // still off: a draft is NEVER written while the library is major-only (that would publish it); it waits and tries again
                        }
                        // also when this run has it on: another copy may have switched it off
                        if (!ungated && !wantOff && !gate.Off && gate.OnHold == null) gate.OnHold = await LibraryModeLock.EnterOnAsync(siteUrl, listId);
                        if (!ungated && gate.Off == wantOff && (wantOff || gate.OnHold != null)) { gate.Active++; entered = true; }
                    }
                    if (!entered && !ungated && !counted)
                    {
                        if (wantOff) gate.WaitingForOff++; else gate.WaitingForOn++;
                        counted = true;
                    }
                }
                givingUp = !entered && !ungated && !wantOff && DateTime.UtcNow > deadline;
                if ((entered || ungated || givingUp) && counted)
                {
                    if (wantOff) gate.WaitingForOff--; else gate.WaitingForOn--;
                    counted = false;
                }
            }
            finally { gate.Mutex.Release(); }
            if (entered) break;
            if (ungated) return await write();   // outside the mutex: other stamps are not held up behind this one
            if (givingUp) return Loc.T("Svc_Meta_DraftStampSkipped");
            await Task.Delay(wantOff ? 150 : 500);
        }

        try { return await write(); }
        finally
        {
            await gate.Mutex.WaitAsync();
            try
            {
                gate.Active--;
                if (gate.Active == 0) { gate.OnHold?.Dispose(); gate.OnHold = null; }
                if (gate.Active == 0 && gate.Off) ScheduleVersionRestore(siteUrl, listId, gate);
            }
            finally { gate.Mutex.Release(); }
        }
    }
}
