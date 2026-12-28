using System.Runtime.InteropServices;

namespace SharePointSmartCopy.Services;

// Entries in the Windows "Application" event log for runs without a window, so monitoring tools can alert on them. The numbers are fixed:
// tools filter on them. No administrator rights are needed; registering the source (see the user guide) only makes the text display cleanly.
public static class WindowsEventLog
{
    public const string Source = "SharePoint Smart Copy";
    public enum Id { Started = 1000, Finished = 1001, FinishedWithProblems = 1002, CouldNotRun = 1003, Crashed = 1004, CertificateExpiring = 1010 }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern IntPtr RegisterEventSourceW(string? server, string source);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool ReportEventW(IntPtr log, ushort type, ushort category, uint id, IntPtr userSid, ushort stringCount, uint dataSize, string[] strings, IntPtr data);
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool DeregisterEventSource(IntPtr log);

    // Best effort: a run never fails because of it.
    public static bool Write(Id id, string text)
    {
        ushort type = id switch { Id.Started or Id.Finished => 4, Id.FinishedWithProblems or Id.CertificateExpiring => 2, _ => 1 };   // information, warning, error
        var log = RegisterEventSourceW(null, Source);
        if (log == IntPtr.Zero) return false;
        try { return ReportEventW(log, type, 0, (uint)id, IntPtr.Zero, 1, 0, [text.Length > 30000 ? text[..30000] : text], IntPtr.Zero); }   // Windows allows 31,839 characters
        finally { DeregisterEventSource(log); }
    }
}
