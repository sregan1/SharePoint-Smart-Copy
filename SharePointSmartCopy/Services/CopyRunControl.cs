using System.Diagnostics;
using System.IO;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

public enum RunControlState { Running, Paused, WaitingForWindow }

// Run controls for the copy in progress: Pause and Resume, a speed limit, and a daily time window. One copy runs at a time in the app, so the
// state is process-wide (the harness leaves it untouched, i.e. never paused, no limit, no window).
//
//  - Pause stops NEW work: no file is taken up and no download chunk is read until Resume. A file already being uploaded or imported finishes.
//    A download in progress holds its connection; if the server drops it during a long pause the download resumes where it stopped.
//  - The speed limit paces the download from the source (megabytes per second, shared by every download), which paces the whole copy.
//  - The time window ("only copy between 20:00 and 06:00", which may cross midnight) pauses new work outside it and resumes by itself inside it.
public static class CopyRunControl
{
    private static volatile bool _paused;
    private static long _bytesPerSecond;
    private static TimeOnly? _from, _to;
    private static readonly object Gate = new();
    private static long _nextSendTicks;

    // Raised (on a thread-pool thread) when Running / Paused / WaitingForWindow changes.
    public static event Action? StateChanged;

    public static bool IsPaused => _paused;
    public static long BytesPerSecond => Interlocked.Read(ref _bytesPerSecond);
    public static (TimeOnly From, TimeOnly To)? Window => _from is { } f && _to is { } t ? (f, t) : null;

    public static RunControlState State => _paused ? RunControlState.Paused : OutsideWindow(TimeOnly.FromDateTime(DateTime.Now)) ? RunControlState.WaitingForWindow : RunControlState.Running;

    // A line for the copy screen: empty while running normally.
    public static string StatusText => State switch
    {
        RunControlState.Paused => Loc.T("Run_Paused"),
        RunControlState.WaitingForWindow => Loc.T("Run_WaitingForWindow", Window!.Value.From.ToString("t"), Window.Value.To.ToString("t")),
        _ => string.Empty,
    };

    public static void Pause() { if (_paused) return; _paused = true; StateChanged?.Invoke(); }
    public static void Resume() { if (!_paused) return; _paused = false; StateChanged?.Invoke(); }

    // Sets the limits for the run about to start. A speed of 0 means no limit; no window means any time.
    public static void Configure(long bytesPerSecond, TimeOnly? from, TimeOnly? to)
    {
        Interlocked.Exchange(ref _bytesPerSecond, Math.Max(0, bytesPerSecond));
        if (from is null || to is null || from == to) { _from = null; _to = null; } else { _from = from; _to = to; }
        _paused = false;
        StateChanged?.Invoke();
    }

    // After a run: nothing stays paused or limited for the next one.
    public static void Reset() => Configure(0, null, null);

    private static bool OutsideWindow(TimeOnly now) =>
        _from is { } f && _to is { } t && !(f < t ? now >= f && now < t : now >= f || now < t);

    // Returns when the run is not paused and the time is inside the window (checked every few seconds while it waits).
    public static async Task WaitWhilePausedAsync(CancellationToken ct)
    {
        var announced = false;
        while (_paused || OutsideWindow(TimeOnly.FromDateTime(DateTime.Now)))
        {
            if (!announced) { announced = true; StateChanged?.Invoke(); }
            await Task.Delay(_paused ? 500 : 5000, ct);
        }
        if (announced) StateChanged?.Invoke();
    }

    // Copies a download to its destination in chunks, so a pause takes effect mid-file and the speed limit applies to every read.
    // A download that sends nothing for StallLimit is given up as a cancellation that is not the caller's, which the download loops retry from
    // where it stopped: the client's own timeout ends once the headers are in, so a dead connection used to hold its file forever.
    private static readonly TimeSpan StallLimit = TimeSpan.FromMinutes(2);
    public static async Task CopyThrottledAsync(Stream source, Stream destination, CancellationToken ct)
    {
        var buffer = new byte[64 * 1024];
        int read;
        using var stall = CancellationTokenSource.CreateLinkedTokenSource(ct);
        while (true)
        {
            if (_paused || (_from != null && OutsideWindow(TimeOnly.FromDateTime(DateTime.Now)))) await WaitWhilePausedAsync(ct);
            stall.CancelAfter(StallLimit);
            read = await source.ReadAsync(buffer.AsMemory(0, buffer.Length), stall.Token);
            stall.CancelAfter(Timeout.InfiniteTimeSpan);
            if (read <= 0) break;
            await destination.WriteAsync(buffer.AsMemory(0, read), ct);
            await PaceAsync(read, ct);
        }
    }

    // A shared allowance: each chunk reserves its share of the next seconds, and the caller waits for its turn.
    private static async Task PaceAsync(int bytes, CancellationToken ct)
    {
        var limit = Interlocked.Read(ref _bytesPerSecond);
        if (limit <= 0) return;
        long waitTicks;
        lock (Gate)
        {
            var now = Stopwatch.GetTimestamp();
            if (_nextSendTicks < now) _nextSendTicks = now;
            _nextSendTicks += bytes * Stopwatch.Frequency / limit;
            waitTicks = _nextSendTicks - now - Stopwatch.Frequency / 10;   // a tenth of a second of burst is free
        }
        if (waitTicks > 0) await Task.Delay(TimeSpan.FromSeconds((double)waitTicks / Stopwatch.Frequency), ct);
    }
}
