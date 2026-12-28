using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

namespace SharePointSmartCopy.Services;

// "Remember sign-in for scheduled jobs" (Settings, off by default): keeps the Microsoft sign-in between runs in a file encrypted for this Windows
// account (DPAPI, the same protection Windows gives saved credentials), so a job started by the Task Scheduler can sign in without a browser.
// One file per app registration in %LOCALAPPDATA%\SharePointSmartCopy\signin. Signing out (Settings) deletes it, and so does turning the setting off.
// The files hold a refresh token: anyone who can run code as the same Windows user can use it, like a browser's saved session.
public static class TokenCacheStore
{
    public static bool Enabled { get; set; }

    private static readonly string Folder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SharePointSmartCopy", "signin");
    private static readonly object Gate = new();

    // Runs one read or write of the folder at a time, in this process and across processes (the window and a scheduled job can run together).
    private static void Locked(Action action)
    {
        lock (Gate)
        {
            Mutex? mutex = null;
            var held = false;
            try
            {
                try
                {
                    mutex = new Mutex(false, @"Global\SharePointSmartCopy-signin-" + Hash(Folder));
                    held = mutex.WaitOne(TimeSpan.FromSeconds(10));
                }
                catch (AbandonedMutexException) { held = true; }   // the other process ended while holding it: the lock is ours
                catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or WaitHandleCannotBeOpenedException) { }
                action();   // without the lock too: writes replace the whole file at once, so the worst case is one lost update
            }
            finally
            {
                if (held) mutex?.ReleaseMutex();
                mutex?.Dispose();
            }
        }
    }

    private static string Hash(string text) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text.ToLowerInvariant())))[..24];

    private static bool IsFileProblem(Exception ex) => ex is CryptographicException or IOException or UnauthorizedAccessException;

    // Through a temporary file, so a reader or a crash never meets half a file.
    private static void WriteProtected(string path, byte[] content)
    {
        Directory.CreateDirectory(Folder);
        var tmp = path + ".tmp";
        File.WriteAllBytes(tmp, ProtectedData.Protect(content, null, DataProtectionScope.CurrentUser));
        File.Move(tmp, path, overwrite: true);
    }

    // ── Which account belongs to which tenant ──
    private static string AccountsPath => Path.Combine(Folder, "accounts.bin");
    private static string AccountKey(string clientId, string tenantId, string siteTenant) => Hash($"{clientId}|{tenantId}|{siteTenant}");

    private static Dictionary<string, string> ReadAccounts()
    {
        try
        {
            return File.Exists(AccountsPath)
                ? JsonSerializer.Deserialize<Dictionary<string, string>>(ProtectedData.Unprotect(File.ReadAllBytes(AccountsPath), null, DataProtectionScope.CurrentUser)) ?? []
                : [];
        }
        catch (Exception ex) when (IsFileProblem(ex) || ex is JsonException) { return []; }
    }

    // The account (MSAL's home account id) that last signed in to this tenant with this registration, or null.
    public static string? FindAccount(string clientId, string tenantId, string siteTenant)
    {
        if (!Enabled || siteTenant.Length == 0) return null;
        string? found = null;
        Locked(() => found = ReadAccounts().GetValueOrDefault(AccountKey(clientId, tenantId, siteTenant)));
        return found;
    }

    public static void RememberAccount(string clientId, string tenantId, string siteTenant, string accountId)
    {
        if (!Enabled || siteTenant.Length == 0) return;
        Locked(() =>
        {
            var all = ReadAccounts();
            var key = AccountKey(clientId, tenantId, siteTenant);
            if (all.GetValueOrDefault(key) == accountId) return;
            all[key] = accountId;
            try { WriteProtected(AccountsPath, JsonSerializer.SerializeToUtf8Bytes(all)); }
            catch (Exception ex) when (IsFileProblem(ex)) { }
        });
    }

    private static string PathFor(string clientId, string tenantId) => Path.Combine(Folder, Hash($"{clientId}|{tenantId}") + ".bin");

    // Always attached; the setting is looked at on each use, so turning it on or off works without restarting the app.
    public static void Attach(ITokenCache cache, string clientId, string tenantId)
    {
        var path = PathFor(clientId, tenantId);
        cache.SetBeforeAccess(args =>
        {
            if (!Enabled) return;
            Locked(() =>
            {
                try { if (File.Exists(path)) args.TokenCache.DeserializeMsalV3(ProtectedData.Unprotect(File.ReadAllBytes(path), null, DataProtectionScope.CurrentUser)); }
                catch (Exception ex) when (IsFileProblem(ex)) { /* an unreadable file means a fresh sign-in */ }
            });
        });
        cache.SetAfterAccess(args =>
        {
            // also when nothing changed but the file is not there yet: the setting was turned on after signing in
            if (!Enabled || !(args.HasStateChanged || (args.HasTokens && !File.Exists(path)))) return;
            Locked(() =>
            {
                try { WriteProtected(path, args.TokenCache.SerializeMsalV3()); }
                catch (Exception ex) when (IsFileProblem(ex)) { }
            });
        });
    }

    public static void Delete(string clientId, string tenantId)
    {
        Locked(() =>
        {
            try { File.Delete(PathFor(clientId, tenantId)); }
            catch (Exception ex) when (IsFileProblem(ex)) { }
        });
    }

    // Every remembered sign-in (turning the setting off, or signing out everywhere).
    public static void DeleteAll()
    {
        Locked(() =>
        {
            try { if (Directory.Exists(Folder)) Directory.Delete(Folder, recursive: true); }
            catch (Exception ex) when (IsFileProblem(ex)) { }
        });
    }
}
