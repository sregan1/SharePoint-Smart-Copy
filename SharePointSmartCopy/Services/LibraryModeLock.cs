using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace SharePointSmartCopy.Services;

// Keeps copies that run at the same time on this PC (a scheduled job and the window, two jobs) from changing a library's minor-version setting
// under each other: see "Keep version labels" in SharePointService.VersionLabels. Each library has two empty lock files. A run holds the "off" one
// open for as long as it needs minor versions off, and the "on" one while it writes to a draft. Windows closes both when a process ends, however
// it ends, so nothing has to be cleaned up after a crash.
internal static class LibraryModeLock
{
    private static readonly string Folder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SharePointSmartCopy", "Locks");

    public sealed class Hold : IDisposable
    {
        private FileStream? _file;
        internal Hold(FileStream? file) => _file = file;
        public void Dispose() => Interlocked.Exchange(ref _file, null)?.Dispose();
    }

    // Needs minor versions off. Null while another copy writes a draft in this library.
    public static Task<Hold?> EnterOffAsync(string siteUrl, string listId) => EnterAsync(PathOf(siteUrl, listId, "off"), PathOf(siteUrl, listId, "on"));

    // Needs minor versions on. Null while another copy has them switched off.
    public static Task<Hold?> EnterOnAsync(string siteUrl, string listId) => EnterAsync(PathOf(siteUrl, listId, "on"), PathOf(siteUrl, listId, "off"));

    // Turning minor versions back on takes two steps. First keep every draft out, while the own hold is still there: between letting go of it and
    // the setting being back on, a draft would otherwise be let in and published. Null when another copy is in the same step for long.
    public static Task<Hold?> KeepDraftsOutAsync(string siteUrl, string listId) => AloneAsync(PathOf(siteUrl, listId, "on"), tries: 100);

    // Then, after letting go of the own hold: null when another copy still needs them off. The last one turns them on.
    public static Task<Hold?> LastOneOffAsync(string siteUrl, string listId) => AloneAsync(PathOf(siteUrl, listId, "off"), tries: 10);

    // Another copy that only looks whether a file is free has it open for a moment: not a reason to give up.
    private static async Task<Hold?> AloneAsync(string path, int tries)
    {
        for (var i = 0; ; i++)
        {
            if (TryOpen(path, alone: true, out var hold)) return hold;
            if (i == tries) return null;
            await Task.Delay(100);
        }
    }

    // Takes the own file first and looks at the other one after that, so two copies that come at the same moment cannot both get in.
    private static async Task<Hold?> EnterAsync(string own, string other)
    {
        for (var i = 0; i < 3; i++)
        {
            if (TryOpen(own, alone: false, out var hold))
            {
                if (TryOpen(other, alone: true, out var look)) { look!.Dispose(); return hold; }
                hold!.Dispose();
            }
            await Task.Delay(Random.Shared.Next(20, 60));
        }
        return null;
    }

    // False only when another handle is in the way. When the file cannot be used at all (no rights, a full disk) the copy goes on as if it were
    // the only one, as it did before these locks existed.
    private static bool TryOpen(string path, bool alone, out Hold? hold)
    {
        hold = null;
        try
        {
            Directory.CreateDirectory(Folder);
            hold = new Hold(new FileStream(path, FileMode.OpenOrCreate, FileAccess.Read, alone ? FileShare.None : FileShare.Read));
            return true;
        }
        catch (IOException ex) when ((ex.HResult & 0xFFFF) is 32 or 33) { return false; }   // sharing or lock violation
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { hold = new Hold(null); return true; }
    }

    private static string PathOf(string siteUrl, string listId, string mode) =>
        Path.Combine(Folder, Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes($"{siteUrl.TrimEnd('/')}|{listId}".ToLowerInvariant())))[..32] + "." + mode);
}
