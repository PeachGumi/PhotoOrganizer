using System.Diagnostics;
using System.Text;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public enum CameraTransport
{
    Usb,
    MassStorage,
    Network,
    Other
}

public sealed record CameraDeviceInfo(
    string DeviceId,
    string Name,
    string? Serial,
    string? PersistentId,
    CameraTransport Transport)
{
    /// <summary>Stable key used for the staging folder (serial, then persistent id, then name).</summary>
    public string DeviceKey => CameraItemKey.DeviceKey(Serial, PersistentId, Name);

    /// <summary>
    /// True when this detection is only a side effect of the camera helper restarting and
    /// re-announcing a camera that was already connected. Automatic import must be suppressed
    /// for such redetections (the device list and manual import still work); a physical
    /// removal followed by a re-arrival is never suppressed.
    /// </summary>
    public bool SuppressAutomaticImport { get; init; }
}

public sealed record CameraDownloadResult(string FilePath, long Size);

/// <summary>
/// Camera access abstraction. Implementations must never expose delete or mutation
/// operations for camera-side content: download is strictly read-only on the device.
/// </summary>
public interface ICameraDeviceService : IDisposable
{
    bool IsAvailable { get; }
    event Action<CameraDeviceInfo>? DeviceConnected;
    event Action<string>? DeviceDisconnected;
    void Start();
    Task<IReadOnlyList<CameraItem>> GetCatalogAsync(string deviceId, CancellationToken cancellationToken);
    Task<CameraDownloadResult> DownloadAsync(
        string deviceId,
        string itemId,
        string directory,
        string fileName,
        CancellationToken cancellationToken);
}

/// <summary>No camera backend (non-macOS platforms, or the helper binary is missing).</summary>
public sealed class NullCameraDeviceService : ICameraDeviceService
{
    public bool IsAvailable => false;
    public event Action<CameraDeviceInfo>? DeviceConnected
    {
        add { }
        remove { }
    }
    public event Action<string>? DeviceDisconnected
    {
        add { }
        remove { }
    }
    public void Start() { }
    public Task<IReadOnlyList<CameraItem>> GetCatalogAsync(string deviceId, CancellationToken cancellationToken) =>
        throw new InvalidOperationException("カメラ取り込み機能はこの環境では利用できません。");
    public Task<CameraDownloadResult> DownloadAsync(
        string deviceId,
        string itemId,
        string directory,
        string fileName,
        CancellationToken cancellationToken) =>
        throw new InvalidOperationException("カメラ取り込み機能はこの環境では利用できません。");
    public void Dispose() { }
}

/// <summary>
/// Talks to the photoorganizer-camera-helper child process over JSON Lines on
/// stdin/stdout. Restarts the helper with exponential backoff after an abnormal exit.
/// </summary>
public sealed class CameraHelperClient : ICameraDeviceService
{
    private const string HelperFileName = "photoorganizer-camera-helper";
    private static readonly TimeSpan DefaultMinimumRestartDelay = TimeSpan.FromSeconds(1);
    private static readonly TimeSpan DefaultMaximumRestartDelay = TimeSpan.FromSeconds(60);
    private static readonly TimeSpan DefaultStabilityWindow = TimeSpan.FromSeconds(30);
    // Longer than the helper's own 90 s catalog timeout, so the helper reports first.
    private static readonly TimeSpan DefaultCatalogResponseTimeout = TimeSpan.FromSeconds(150);
    private const int DefaultMaxConsecutiveUnexpectedExits = 5;

    private readonly string _helperPath;
    private readonly Func<bool> _platformCheck;
    private readonly object _gate = new();
    private readonly Dictionary<long, TaskCompletionSource<CameraHelperProtocol.HelperMessage>> _pending = [];
    private readonly Dictionary<string, CameraDeviceInfo> _devices = new(StringComparer.Ordinal);
    private readonly bool _allowMassStorage;

    private readonly TimeSpan _minimumRestartDelay;
    private readonly TimeSpan _maximumRestartDelay;
    private readonly TimeSpan _stabilityWindow;
    private readonly int _maxConsecutiveUnexpectedExits;
    private readonly TimeSpan _catalogResponseTimeout;
    private readonly SemaphoreSlim _writeLock = new(1, 1);
    private readonly HashSet<string> _redetectedDeviceKeys = new(StringComparer.Ordinal);

    private Process? _process;
    private int _disposed;
    private int _started;
    private int _nextRequestId;
    private TimeSpan _restartDelay;
    private int _restartGeneration;
    private int _consecutiveUnexpectedExits;
    private bool _restartCapReached;

    /// <summary>
    /// True once the helper has died unexpectedly too many times in a row and the client
    /// has stopped restarting it. Restart loops otherwise spin the process (and re-announce
    /// the camera) forever. A helper that survives the stability window resets the counter.
    /// </summary>
    public bool IsRestartCapReached
    {
        get { lock (_gate) return _restartCapReached; }
    }

    public CameraHelperClient()
        : this(Path.Combine(AppContext.BaseDirectory, HelperFileName), static () => OperatingSystem.IsMacOS())
    {
    }

    /// <summary>Test-friendly constructor: explicit helper executable path and platform gate.</summary>
    public CameraHelperClient(string helperPath, Func<bool>? platformCheck = null)
        : this(
            helperPath,
            platformCheck,
            DefaultMinimumRestartDelay,
            DefaultMaximumRestartDelay,
            DefaultStabilityWindow,
            DefaultMaxConsecutiveUnexpectedExits,
            DefaultCatalogResponseTimeout)
    {
    }

    /// <summary>
    /// Timing-injectable constructor for tests. Production code uses the defaults above;
    /// the restart-cap and catalog-timeout behavior must be exercisable in seconds, not minutes.
    /// </summary>
    internal CameraHelperClient(
        string helperPath,
        Func<bool>? platformCheck,
        TimeSpan minimumRestartDelay,
        TimeSpan maximumRestartDelay,
        TimeSpan stabilityWindow,
        int maxConsecutiveUnexpectedExits,
        TimeSpan catalogResponseTimeout)
    {
        _helperPath = helperPath;
        _platformCheck = platformCheck ?? (static () => OperatingSystem.IsMacOS());
        _allowMassStorage = string.Equals(
            Environment.GetEnvironmentVariable("PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE"),
            "1",
            StringComparison.Ordinal);
        _minimumRestartDelay = minimumRestartDelay;
        _maximumRestartDelay = maximumRestartDelay;
        _stabilityWindow = stabilityWindow;
        _maxConsecutiveUnexpectedExits = maxConsecutiveUnexpectedExits;
        _catalogResponseTimeout = catalogResponseTimeout;
        _restartDelay = minimumRestartDelay;
    }

    public bool IsAvailable => _platformCheck() && File.Exists(_helperPath);

    public event Action<CameraDeviceInfo>? DeviceConnected;
    public event Action<string>? DeviceDisconnected;

    public void Start()
    {
        if (Interlocked.CompareExchange(ref _started, 1, 0) != 0) return;
        if (!IsAvailable) return;
        StartHelperProcess();
    }

    public async Task<IReadOnlyList<CameraItem>> GetCatalogAsync(string deviceId, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(deviceId);
        var response = await SendRequestAsync(
            CameraHelperProtocol.BuildCatalogCommand(NextRequestId(), deviceId),
            _catalogResponseTimeout,
            cancellationToken).ConfigureAwait(false);

        if (response.Type == "error")
        {
            throw new IOException(FormatHelperError(response));
        }

        if (response.Type != "catalog"
            || response.Items is null
            || !response.CatalogItemsWerePresent
            || response.CatalogMalformed)
        {
            // An incomplete or structurally invalid catalog must never surface as a
            // successful scan of zero items: the import planner would treat the camera
            // as empty and skip media that is actually there.
            throw new IOException("カメラヘルパーから不完全なカタログ応答を受け取りました。");
        }

        return response.Items
            .Select(item => new CameraItem(
                item.ItemId,
                item.Path,
                item.Name,
                item.Size,
                item.Created,
                item.Modified))
            .ToArray();
    }

    public async Task<CameraDownloadResult> DownloadAsync(
        string deviceId,
        string itemId,
        string directory,
        string fileName,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(deviceId);
        ArgumentNullException.ThrowIfNull(itemId);
        var response = await SendRequestAsync(
            CameraHelperProtocol.BuildDownloadCommand(NextRequestId(), deviceId, itemId, directory, fileName),
            // Large videos legitimately take minutes. A stalled transfer is cancelled by the
            // helper's no-progress watchdog, and the caller applies a size-based per-file timeout.
            Timeout.InfiniteTimeSpan,
            cancellationToken).ConfigureAwait(false);

        if (response.Type == "error")
        {
            throw new IOException(FormatHelperError(response));
        }

        if (response.Type != "downloaded"
            || string.IsNullOrWhiteSpace(response.File)
            || response.Size is null)
        {
            throw new IOException("カメラヘルパーから不正なダウンロード応答を受け取りました。");
        }

        return new CameraDownloadResult(response.File, response.Size.Value);
    }

    private long NextRequestId() => Interlocked.Increment(ref _nextRequestId);

    private static string FormatHelperError(CameraHelperProtocol.HelperMessage response)
    {
        var detail = string.IsNullOrWhiteSpace(response.Message) ? "不明なエラー" : response.Message;
        return $"カメラヘルパーエラー ({response.Code ?? "unknown"}): {detail}";
    }

    private async Task<CameraHelperProtocol.HelperMessage> SendRequestAsync(
        string commandLine,
        TimeSpan responseTimeout,
        CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(Volatile.Read(ref _disposed) != 0, this);
        cancellationToken.ThrowIfCancellationRequested();
        if (Volatile.Read(ref _started) == 0) Start();
        if (!IsAvailable) throw new InvalidOperationException("カメラヘルパーが見つかりません。");

        // The request id lives in the command line itself; extract it by parsing so the
        // serialized form and the dispatch key can never diverge.
        long requestId;
        using (var document = System.Text.Json.JsonDocument.Parse(commandLine))
        {
            requestId = document.RootElement.GetProperty("requestId").GetInt64();
        }

        var completion = new TaskCompletionSource<CameraHelperProtocol.HelperMessage>(
            TaskCreationOptions.RunContinuationsAsynchronously);

        Process process;
        lock (_gate)
        {
            process = _process ?? throw new IOException("カメラヘルパーが起動していません。");
            _pending[requestId] = completion;
        }

        // Requests race a finite deadline: a helper that never answers (stuck inside
        // ImageCaptureCore, deadlocked scan, ...) must not block the import pipeline
        // forever. The kill on timeout counts as an unexpected exit for the restart cap.
        using var deadline = new Timer(
            static state =>
            {
                var (source, request, timedOutProcess, owner) =
                    ((TaskCompletionSource<CameraHelperProtocol.HelperMessage>, long, Process, CameraHelperClient))state!;
                lock (owner._gate)
                {
                    if (!owner._pending.ContainsKey(request)) return; // answered in time
                }
                Trace.WriteLine($"Photo Organizer camera helper did not answer request {request} within the deadline; restarting it.");
                source.TrySetException(new IOException("カメラヘルパーからの応答が期限までに返りませんでした。"));
                try
                {
                    if (ReferenceEquals(owner._process, timedOutProcess) && !timedOutProcess.HasExited)
                    {
                        timedOutProcess.Kill(entireProcessTree: true);
                    }
                }
                catch (Exception exception)
                {
                    Trace.WriteLine($"Photo Organizer camera helper kill after deadline failed: {exception.Message}");
                }
            },
            (completion, requestId, process, this),
            responseTimeout,
            Timeout.InfiniteTimeSpan);

        try
        {
            // stdin is a single stream shared by every request; without serialization two
            // concurrent writes can interleave and corrupt both JSON lines. The queue drains
            // even when one request is cancelled because responses are matched by requestId.
            await _writeLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                await process.StandardInput.WriteLineAsync(commandLine).ConfigureAwait(false);
                await process.StandardInput.FlushAsync().ConfigureAwait(false);
            }
            finally
            {
                _writeLock.Release();
            }
        }
        catch (OperationCanceledException)
        {
            lock (_gate) _pending.Remove(requestId);
            throw;
        }
        catch (Exception exception)
        {
            lock (_gate) _pending.Remove(requestId);
            throw new IOException("カメラヘルパーへの要求送信に失敗しました。", exception);
        }

        using var registration = cancellationToken.Register(static state =>
        {
            var source = (TaskCompletionSource<CameraHelperProtocol.HelperMessage>)state!;
            source.TrySetCanceled();
        }, completion);

        try
        {
            // A late response after cancellation is dropped: the pending entry has
            // already been removed, so the read loop can no longer resolve it.
            return await completion.Task.ConfigureAwait(false);
        }
        finally
        {
            lock (_gate) _pending.Remove(requestId);
        }
    }

    private void StartHelperProcess()
    {
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0) return;
            if (_process is not null) return;
        }

        Process process;
        try
        {
            process = new Process
            {
                StartInfo = new ProcessStartInfo
                {
                    FileName = _helperPath,
                    UseShellExecute = false,
                    RedirectStandardInput = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                    CreateNoWindow = true
                }
            };
            process.StartInfo.ArgumentList.Add("serve");
            process.EnableRaisingEvents = true;
            process.Exited += OnHelperExited;
            if (!process.Start())
            {
                process.Dispose();
                throw new IOException("カメラヘルパーを起動できませんでした。");
            }
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera helper start failed: {exception}");
            ScheduleRestart();
            return;
        }

        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || _process is not null)
            {
                try { process.Kill(entireProcessTree: true); } catch { }
                process.Dispose();
                return;
            }
            _process = process;
        }

        // stderr is diagnostic-only; drain it so a noisy helper cannot block on a full pipe.
        _ = Task.Run(async () =>
        {
            try
            {
                while (await process.StandardError.ReadLineAsync().ConfigureAwait(false) is { } line)
                {
                    Trace.WriteLine($"photoorganizer-camera-helper stderr: {line}");
                }
            }
            catch (Exception exception)
            {
                Trace.WriteLine($"Photo Organizer camera helper stderr read failed: {exception.Message}");
            }
        });

        _ = Task.Run(() => ReadStdoutLoopAsync(process));
    }

    private async Task ReadStdoutLoopAsync(Process process)
    {
        try
        {
            while (await process.StandardOutput.ReadLineAsync().ConfigureAwait(false) is { } line)
            {
                if (Volatile.Read(ref _disposed) != 0) return;
                HandleLine(line);
            }
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera helper stdout read failed: {exception.Message}");
        }
    }

    private void HandleLine(string line)
    {
        var message = CameraHelperProtocol.ParseLine(line);
        if (message is null)
        {
            Trace.WriteLine($"Photo Organizer camera helper emitted an unparsable line: {line}");
            return;
        }

        switch (message.Type)
        {
            case "ready":
                // Deliberately no backoff reset here: a helper stuck in a crash loop still
                // emits "ready" on every start, so resetting the delay/counters on this line
                // would hide the loop forever. Stability is measured by uptime at exit instead.
                break;

            case "deviceAdded":
                if (message.Device is null) return;
                HandleDeviceAdded(message.Device);
                break;

            case "deviceRemoved":
                if (!string.IsNullOrWhiteSpace(message.DeviceId)) HandleDeviceRemoved(message.DeviceId);
                break;

            case "catalog":
            case "downloaded":
            case "error":
                if (message.RequestId is { } id)
                {
                    TaskCompletionSource<CameraHelperProtocol.HelperMessage>? completion;
                    lock (_gate) _pending.TryGetValue(id, out completion);
                    completion?.TrySetResult(message);
                }
                break;

            case "log":
                Trace.WriteLine($"photoorganizer-camera-helper: {message.Message}");
                break;
        }
    }

    private void HandleDeviceAdded(CameraHelperProtocol.DeviceAddedEvent added)
    {
        if (!IsMassStorageAllowed(added.Transport)) return;

        var transport = added.Transport switch
        {
            "usb" => CameraTransport.Usb,
            "massStorage" => CameraTransport.MassStorage,
            "network" => CameraTransport.Network,
            _ => CameraTransport.Other
        };
        var info = new CameraDeviceInfo(added.DeviceId, added.Name, added.Serial, added.PersistentId, transport);
        lock (_gate)
        {
            if (_redetectedDeviceKeys.Remove(info.DeviceKey))
            {
                // Suppressed exactly once: the key exists to mark this one re-announcement as
                // a restart artifact, and delivering that suppression consumes it. A removal
                // that happened while the helper was down never produced deviceRemoved, so
                // without consuming the key here every later genuine replug would stay
                // suppressed until the app restarts. A subsequent helper restart re-adds the
                // keys of everything still connected, preserving crash-loop protection.
                info = info with { SuppressAutomaticImport = true };
            }
            _devices[added.DeviceId] = info;
        }
        RaiseSafe(DeviceConnected, info, "deviceConnected");
    }

    private bool IsMassStorageAllowed(string transport) =>
        !string.Equals(transport, "massStorage", StringComparison.Ordinal) || _allowMassStorage;

    private void HandleDeviceRemoved(string deviceId)
    {
        bool known;
        lock (_gate)
        {
            if (_devices.TryGetValue(deviceId, out var removed))
            {
                // A physically observed removal means the next arrival of this camera is
                // genuine user intent again, not a restart artifact.
                _redetectedDeviceKeys.Remove(removed.DeviceKey);
            }
            known = _devices.Remove(deviceId);
        }
        if (known) RaiseSafe(DeviceDisconnected, deviceId, "deviceDisconnected");
    }

    private void OnHelperExited(object? sender, EventArgs e)
    {
        if (sender is not Process process) return;

        string[] disconnected;
        lock (_gate)
        {
            if (ReferenceEquals(_process, process)) _process = null;
            foreach (var completion in _pending.Values)
            {
                completion.TrySetException(new IOException("カメラヘルパーが予期せず終了しました。"));
            }
            _pending.Clear();

            // Count consecutive short-lived exits. A helper that survived the stability
            // window was a healthy session that happened to end, so the counter resets;
            // a helper that keeps dying quickly is a loop and is capped regardless of
            // whether it emitted "ready" (it always does, right before crashing).
            try
            {
                if (process.StartTime + _stabilityWindow > DateTime.Now)
                {
                    _consecutiveUnexpectedExits++;
                }
                else
                {
                    _consecutiveUnexpectedExits = 0;
                }
            }
            catch
            {
                _consecutiveUnexpectedExits++;
            }
            if (_consecutiveUnexpectedExits >= _maxConsecutiveUnexpectedExits && !_restartCapReached)
            {
                _restartCapReached = true;
                Trace.WriteLine(
                    $"Photo Organizer camera helper exited unexpectedly {_consecutiveUnexpectedExits} times in a row; automatic restart is disabled until the app restarts.");
            }

            // Remember which cameras were connected so their re-announcement after the
            // restart can be marked as a redetection rather than a genuine arrival.
            foreach (var device in _devices.Values)
            {
                _redetectedDeviceKeys.Add(device.DeviceKey);
            }
            disconnected = [.. _devices.Keys];
            _devices.Clear();
        }

        process.Dispose();

        // A helper restart rebuilds device sessions from scratch, so every previously
        // reported device is gone even if the physical camera never moved.
        foreach (var deviceId in disconnected)
        {
            RaiseSafe(DeviceDisconnected, deviceId, "deviceDisconnected");
        }

        if (Volatile.Read(ref _disposed) != 0) return;
        bool capped;
        lock (_gate) capped = _restartCapReached;
        if (capped)
        {
            Trace.WriteLine($"Photo Organizer camera helper exited (code {SafeExitCode(process)}); not restarting because the consecutive-exit cap was reached.");
            return;
        }
        Trace.WriteLine($"Photo Organizer camera helper exited (code {SafeExitCode(process)}); scheduling restart.");
        ScheduleRestart();
    }

    private static int SafeExitCode(Process process)
    {
        try { return process.ExitCode; }
        catch { return -1; }
    }

    private void ScheduleRestart()
    {
        TimeSpan delay;
        int generation;
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || _restartCapReached) return;
            delay = _restartDelay;
            _restartDelay = TimeSpan.FromTicks(Math.Min(_restartDelay.Ticks * 2, _maximumRestartDelay.Ticks));
            generation = ++_restartGeneration;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                await Task.Delay(delay).ConfigureAwait(false);
                if (Volatile.Read(ref _disposed) != 0) return;
                lock (_gate)
                {
                    if (generation != _restartGeneration || _process is not null) return;
                }
                StartHelperProcess();
            }
            catch (Exception exception)
            {
                Trace.WriteLine($"Photo Organizer camera helper restart failed: {exception.Message}");
            }
        });
    }

    private static void RaiseSafe<T>(Action<T>? handler, T value, string name)
    {
        if (handler is null) return;
        try
        {
            handler(value);
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera {name} subscriber failed: {exception}");
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return;

        Process? process;
        lock (_gate)
        {
            process = _process;
            _process = null;
            foreach (var completion in _pending.Values)
            {
                completion.TrySetException(new ObjectDisposedException(nameof(CameraHelperClient)));
            }
            _pending.Clear();
            _devices.Clear();
        }

        if (process is null) return;

        try
        {
            process.Exited -= OnHelperExited;
            // The helper exits when stdin closes; give it a short grace period first.
            try { process.StandardInput.Close(); } catch { }
            if (!process.WaitForExit(2000))
            {
                try { process.Kill(entireProcessTree: true); } catch { }
                process.WaitForExit(2000);
            }
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera helper shutdown failed: {exception.Message}");
        }
        finally
        {
            process.Dispose();
        }
    }
}
