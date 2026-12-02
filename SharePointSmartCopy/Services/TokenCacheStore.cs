using System.IO;
using System.Security.Cryptography;
using System.Text;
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

    private static string PathFor(string clientId, string tenantId)
    {
        var key = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes($"{clientId}|{tenantId}".ToLowerInvariant())))[..24];
        return Path.Combine(Folder, key + ".bin");
    }

    public static void Attach(ITokenCache cache, string clientId, string tenantId)
    {
        var path = PathFor(clientId, tenantId);
        cache.SetBeforeAccess(args =>
        {
            lock (Gate)
            {
                try { if (File.Exists(path)) args.TokenCache.DeserializeMsalV3(ProtectedData.Unprotect(File.ReadAllBytes(path), null, DataProtectionScope.CurrentUser)); }
                catch (Exception ex) when (ex is CryptographicException or IOException or UnauthorizedAccessException) { /* an unreadable file means a fresh sign-in */ }
            }
        });
        cache.SetAfterAccess(args =>
        {
            if (!args.HasStateChanged) return;
            lock (Gate)
            {
                try
                {
                    Directory.CreateDirectory(Folder);
                    File.WriteAllBytes(path, ProtectedData.Protect(args.TokenCache.SerializeMsalV3(), null, DataProtectionScope.CurrentUser));
                }
                catch (Exception ex) when (ex is CryptographicException or IOException or UnauthorizedAccessException) { }
            }
        });
    }

    public static void Delete(string clientId, string tenantId)
    {
        lock (Gate)
        {
            try { File.Delete(PathFor(clientId, tenantId)); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }

    // Every remembered sign-in (turning the setting off, or signing out everywhere).
    public static void DeleteAll()
    {
        lock (Gate)
        {
            try { if (Directory.Exists(Folder)) Directory.Delete(Folder, recursive: true); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }
}
