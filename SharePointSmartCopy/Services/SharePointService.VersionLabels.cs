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
// at the same time: this gate switches the library setting off while published-file stamps run, back on as soon as the last one ends
// (and drafts wait while it is off). The off state is written to a small file so a crash cannot leave a library in major-only mode:
// RestorePendingMinorVersionsAsync turns it back on at the next run.
public partial class SharePointService
{
    // Set from the "Keep version labels" copy option. Off = stamps run as they always did.
    public bool KeepVersionLabels { get; set; }

    private sealed class VersionGate
    {
        public readonly SemaphoreSlim Mutex = new(1, 1);
        public int Active;
        public bool Off;
        public bool? MinorEnabled;   // null = not read yet
        public bool Unavailable;     // the setting could not be changed (no Manage Lists permission): stamp as before
    }
    private readonly ConcurrentDictionary<string, VersionGate> _versionGates = new(StringComparer.OrdinalIgnoreCase);

    private static readonly string PendingRestorePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy", "pending-minor-versions.json");
    private static readonly object PendingLock = new();
    private sealed record PendingRestore(string SiteUrl, string ListId);

    private static void SavePending(string siteUrl, string listId, bool add)
    {
        lock (PendingLock)
        {
            try
            {
                var list = File.Exists(PendingRestorePath)
                    ? JsonSerializer.Deserialize<List<PendingRestore>>(File.ReadAllText(PendingRestorePath)) ?? []
                    : [];
                list.RemoveAll(p => p.SiteUrl.Equals(siteUrl, StringComparison.OrdinalIgnoreCase) && p.ListId.Equals(listId, StringComparison.OrdinalIgnoreCase));
                if (add) list.Add(new PendingRestore(siteUrl, listId));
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
        List<PendingRestore> list;
        lock (PendingLock)
        {
            try { list = File.Exists(PendingRestorePath) ? JsonSerializer.Deserialize<List<PendingRestore>>(File.ReadAllText(PendingRestorePath)) ?? [] : []; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return; }
        }
        foreach (var p in list)
            if (await SetMinorVersionsAsync(p.SiteUrl, p.ListId, true)) SavePending(p.SiteUrl, p.ListId, false);
    }

    private async Task<bool> SetMinorVersionsAsync(string siteUrl, string listId, bool on)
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
                r.Content = new StringContent(on ? "{\"EnableMinorVersions\":true}" : "{\"EnableMinorVersions\":false}", Encoding.UTF8, "application/json");
                return r;
            }, siteUrl);
            return resp.IsSuccessStatusCode;
        }
        catch (Exception) { return false; }
    }

    // null = could not be read (throttled, refused): the answer is not cached, the next stamp asks again.
    private async Task<bool?> ReadMinorEnabledAsync(string siteUrl, string listId)
    {
        try
        {
            using var resp = await SendSharePointRequestAsync(token =>
            {
                var r = new HttpRequestMessage(HttpMethod.Get, $"{siteUrl.TrimEnd('/')}/_api/web/lists('{listId}')?$select=EnableMinorVersions");
                r.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                r.Headers.Accept.ParseAdd("application/json;odata=nometadata");
                return r;
            }, siteUrl);
            if (!resp.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
            return doc.RootElement.TryGetProperty("EnableMinorVersions", out var e) ? e.ValueKind == JsonValueKind.True : null;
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

    // At the end of a run: turns minor versions back on for any library still switched off (a restore that failed in the run).
    // Returns the addresses of the libraries that could not be restored (they stay in the pending file for the next run), or empty.
    public async Task<List<string>> FlushVersionLabelGatesAsync()
    {
        var failed = new List<string>();
        foreach (var (key, gate) in _versionGates)
        {
            if (!gate.Off) continue;
            var parts = key.Split('|');
            await gate.Mutex.WaitAsync();
            try
            {
                if (gate.Active > 0 || !gate.Off) continue;
                if (await SetMinorVersionsAsync(parts[0], parts[1], true)) { gate.Off = false; SavePending(parts[0], parts[1], false); }
                else failed.Add(parts[0]);
            }
            finally { gate.Mutex.Release(); }
        }
        return failed;
    }

    // Runs a stamp (a write of Editor/Modified) so it does not bump a published file's version. No effect unless KeepVersionLabels is on,
    // the library has minor versions, and the item is a file.
    internal async Task<T> WithVersionLabelKeptAsync<T>(string siteUrl, string listId, int itemNo, Func<Task<T>> write)
    {
        if (!KeepVersionLabels) return await write();
        var gate = _versionGates.GetOrAdd($"{siteUrl.TrimEnd('/')}|{listId}", _ => new VersionGate());
        gate.MinorEnabled ??= await ReadMinorEnabledAsync(siteUrl, listId);
        if (gate.MinorEnabled != true || gate.Unavailable) return await write();   // not read yet (null): this stamp goes ahead, the next asks again
        var published = await IsPublishedFileAsync(siteUrl, listId, itemNo);
        if (published == null) return await write();
        var wantOff = published.Value;

        // enter: wait until the library is in the mode this write needs (other writes of the same kind can share it)
        while (true)
        {
            var entered = false;
            await gate.Mutex.WaitAsync();
            try
            {
                if (gate.Unavailable) { entered = false; }
                else if (gate.Active == 0 || gate.Off == wantOff)
                {
                    if (gate.Active == 0 && gate.Off != wantOff)
                    {
                        if (wantOff)
                        {
                            SavePending(siteUrl, listId, true);
                            if (await SetMinorVersionsAsync(siteUrl, listId, false)) gate.Off = true;
                            else { SavePending(siteUrl, listId, false); gate.Unavailable = true; }
                        }
                        else
                        {
                            if (await SetMinorVersionsAsync(siteUrl, listId, true)) { SavePending(siteUrl, listId, false); gate.Off = false; }
                            else gate.Unavailable = true;
                        }
                    }
                    if (!gate.Unavailable) { gate.Active++; entered = true; }
                }
            }
            finally { gate.Mutex.Release(); }
            if (entered) break;
            if (gate.Unavailable) return await write();   // outside the mutex: other stamps are not held up behind this one
            await Task.Delay(150);
        }

        try { return await write(); }
        finally
        {
            await gate.Mutex.WaitAsync();
            try
            {
                gate.Active--;
                if (gate.Active == 0 && gate.Off)
                {
                    // restore right away: the window in which other saves in the library become major versions is as short as possible
                    for (var i = 0; i < 3 && gate.Off; i++)
                    {
                        if (await SetMinorVersionsAsync(siteUrl, listId, true)) { gate.Off = false; SavePending(siteUrl, listId, false); }
                        else await Task.Delay(1000);
                    }
                }
            }
            finally { gate.Mutex.Release(); }
        }
    }
}
