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
    private static readonly TimeSpan DefaultRetirementTimeout = TimeSpan.FromSeconds(10);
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
    private readonly Action<Process> _killHelperProcess;
    private readonly TimeSpan _retirementTimeout;
    private readonly SemaphoreSlim _writeLock = new(1, 1);

    private Process? _process;
    private TaskCompletionSource? _helperRecovery;
    private Timer? _retirementDeadline;
    private bool _retiringForCancellation;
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
        TimeSpan catalogResponseTimeout,
        Action<Process>? killHelperProcess = null,
        TimeSpan? retirementTimeout = null)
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
        _killHelperProcess = killHelperProcess ?? (static process => process.Kill(entireProcessTree: true));
        _retirementTimeout = retirementTimeout ?? DefaultRetirementTimeout;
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

        CancellationTokenRegistration registration = default;
        Timer? deadline = null;
        try
        {
            // A request waiting for stdin or a replacement can be cancelled without retiring a helper.
            while (true)
            {
                Task? recovery;
                await _writeLock.WaitAsync(cancellationToken).ConfigureAwait(false);
                try
                {
                    Process? process = null;
                    Task? write = null;
                    lock (_gate)
                    {
                        ObjectDisposedException.ThrowIf(Volatile.Read(ref _disposed) != 0, this);
                        cancellationToken.ThrowIfCancellationRequested();
                        recovery = _helperRecovery?.Task;
                        if (recovery is null)
                        {
                            process = _process ?? throw new IOException("カメラヘルパーが起動していません。");
                            _pending.Add(requestId, completion);
                            write = process.StandardInput.WriteLineAsync(commandLine);
                        }
                    }

                    if (process is not null)
                    {
                        await AwaitSubmittedLineAsync(write!, completion.Task).ConfigureAwait(false);
                        registration = cancellationToken.Register(() =>
                            RetireHelperForRequest(process, requestId, completion, cancellationToken));
                        // Catalogs need a deadline; large downloads use their caller's token instead.
                        if (responseTimeout != Timeout.InfiniteTimeSpan)
                        {
                            deadline = new Timer(_ => RetireHelperForRequest(process, requestId, completion, null),
                                null, responseTimeout, Timeout.InfiniteTimeSpan);
                        }
                        break;
                    }
                }
                finally
                {
                    _writeLock.Release();
                }

                // Each waiter observes its own generation's outcome even if a replacement
                // starts before its continuation runs. Do not queue them behind one waiter.
                await recovery!.WaitAsync(cancellationToken).ConfigureAwait(false);
            }

            return await completion.Task.ConfigureAwait(false);
        }
        finally
        {
            deadline?.Dispose();
            registration.Dispose();
            lock (_gate) _pending.Remove(requestId);
        }
    }

    private static async Task AwaitSubmittedLineAsync(Task write, Task completion)
    {
        // Process.StandardInput auto-flushes. Do not arm retirement until the complete
        // JSON line has been submitted to that process.
        try
        {
            await write.ConfigureAwait(false);
        }
        catch (Exception exception) when (exception is IOException or InvalidOperationException)
        {
            if (!completion.IsCompleted)
                throw new IOException("カメラヘルパーへの要求送信に失敗しました。", exception);
        }
    }

    private void RetireHelperForRequest(
        Process process,
        long requestId,
        TaskCompletionSource<CameraHelperProtocol.HelperMessage> completion,
        CancellationToken? cancellationToken)
    {
        TaskCompletionSource recovery;
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || !ReferenceEquals(_process, process)
                || !_pending.TryGetValue(requestId, out var pending) || !ReferenceEquals(pending, completion)) return;

            var won = cancellationToken is { } token
                ? completion.TrySetCanceled(token)
                : completion.TrySetException(new IOException("カメラヘルパーからの応答が期限までに返りませんでした。"));
            if (!won || _helperRecovery is not null) return;

            // Block admissions until the exited helper is disposed and its replacement
            // has started. Kill does not wait for the Exited callback under this lock.
            _helperRecovery = recovery = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            _retiringForCancellation = cancellationToken.HasValue;
            _retirementDeadline = new Timer(_ => FailRecovery(process, recovery,
                    new IOException("カメラヘルパーの終了を期限までに確認できませんでした。")),
                null, _retirementTimeout, Timeout.InfiniteTimeSpan);
        }

        // Kill may block in a Process API. Keep it off the cancellation callback and
        // outside _gate so it cannot delay caller settlement or the watchdog.
        _ = Task.Run(() => TryKillRetiringHelper(process, recovery));
    }

    private void TryKillRetiringHelper(Process process, TaskCompletionSource recovery)
    {
        try
        {
            if (!process.HasExited) _killHelperProcess(process);
        }
        catch (InvalidOperationException)
        {
            // The process has already exited or disposal won the race.
        }
        catch (Exception exception)
        {
            FailRecovery(process, recovery, new IOException("カメラヘルパーを終了できませんでした。", exception));
            Trace.WriteLine($"Photo Organizer camera helper kill failed: {exception.Message}");
        }
    }

    private void FailRecovery(Process process, TaskCompletionSource recovery, IOException failure)
    {
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || !ReferenceEquals(_process, process)
                || !ReferenceEquals(_helperRecovery, recovery) || !recovery.TrySetException(failure)) return;

            // Keep the failed generation installed until Exited confirms it is safe
            // to replace the process. Observe the fault even if there are no admissions.
            _ = recovery.Task.Exception;
            StopRetirementDeadline();
            foreach (var completion in _pending.Values) completion.TrySetException(failure);
        }
    }

    private void StopRetirementDeadline()
    {
        // Caller holds _gate. A queued callback still has to match process and generation.
        _retirementDeadline?.Dispose();
        _retirementDeadline = null;
    }

    private void FinishRecovery()
    {
        // Caller holds _gate.
        StopRetirementDeadline();
        _helperRecovery?.TrySetResult();
        _helperRecovery = null;
        _retiringForCancellation = false;
    }

    private void StartHelperProcess()
    {
        Process process;
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || _process is not null || _restartCapReached) return;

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
            try
            {
                if (!process.Start()) throw new IOException("カメラヘルパーを起動できませんでした。");
            }
            catch (Exception exception)
            {
                process.Dispose();
                FinishRecovery();
                Trace.WriteLine($"Photo Organizer camera helper start failed: {exception}");
                ScheduleRestart();
                return;
            }

            _process = process;
            FinishRecovery();
            process.Exited += OnHelperExited;
            process.EnableRaisingEvents = true;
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
                HandleLine(process, line);
            }
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera helper stdout read failed: {exception.Message}");
        }
    }

    private void HandleLine(Process process, string line)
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
                HandleDeviceAdded(process, message.Device);
                break;

            case "deviceRemoved":
                if (!string.IsNullOrWhiteSpace(message.DeviceId)) HandleDeviceRemoved(process, message.DeviceId);
                break;

            case "catalog":
            case "downloaded":
            case "error":
                if (message.RequestId is { } id)
                {
                    lock (_gate)
                    {
                        if (ReferenceEquals(_process, process) && _helperRecovery is null
                            && _pending.TryGetValue(id, out var completion)) completion.TrySetResult(message);
                    }
                }
                break;

            case "log":
                Trace.WriteLine($"photoorganizer-camera-helper: {message.Message}");
                break;
        }
    }

    private void HandleDeviceAdded(Process process, CameraHelperProtocol.DeviceAddedEvent added)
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
            if (!ReferenceEquals(_process, process) || _helperRecovery is not null) return;
            _devices[added.DeviceId] = info;
        }
        RaiseSafe(DeviceConnected, info, "deviceConnected");
    }

    private bool IsMassStorageAllowed(string transport) =>
        !string.Equals(transport, "massStorage", StringComparison.Ordinal) || _allowMassStorage;

    private void HandleDeviceRemoved(Process process, string deviceId)
    {
        bool known;
        lock (_gate)
        {
            if (!ReferenceEquals(_process, process) || _helperRecovery is not null) return;
            known = _devices.Remove(deviceId);
        }
        if (known) RaiseSafe(DeviceDisconnected, deviceId, "deviceDisconnected");
    }

    private void OnHelperExited(object? sender, EventArgs e)
    {
        if (sender is not Process process) return;

        string[] disconnected;
        int exitCode;
        bool capped;
        bool restartImmediately;
        lock (_gate)
        {
            if (!ReferenceEquals(_process, process)) return;
            _process = null;
            StopRetirementDeadline();
            exitCode = SafeExitCode(process);
            restartImmediately = _retiringForCancellation;
            foreach (var completion in _pending.Values)
            {
                completion.TrySetException(new IOException("カメラヘルパーが予期せず終了しました。"));
            }
            _pending.Clear();

            // Count consecutive short-lived exits. A helper that survived the stability
            // window was a healthy session that happened to end, so the counter resets;
            // a helper that keeps dying quickly is a loop and is capped regardless of
            // whether it emitted "ready" (it always does, right before crashing).
            if (!_retiringForCancellation)
            {
                try
                {
                    _consecutiveUnexpectedExits = process.StartTime + _stabilityWindow > DateTime.Now
                        ? _consecutiveUnexpectedExits + 1 : 0;
                }
                catch
                {
                    _consecutiveUnexpectedExits++;
                }
            }
            if (_consecutiveUnexpectedExits >= _maxConsecutiveUnexpectedExits && !_restartCapReached)
            {
                _restartCapReached = true;
                Trace.WriteLine(
                    $"Photo Organizer camera helper exited unexpectedly {_consecutiveUnexpectedExits} times in a row; automatic restart is disabled until the app restarts.");
            }

            disconnected = [.. _devices.Keys];
            _devices.Clear();
            process.Dispose();
            capped = _restartCapReached;
            if (capped || _helperRecovery?.Task.IsFaulted == true) FinishRecovery();
        }

        // A helper restart rebuilds device sessions from scratch, so every previously
        // reported device is gone even if the physical camera never moved.
        foreach (var deviceId in disconnected)
        {
            RaiseSafe(DeviceDisconnected, deviceId, "deviceDisconnected");
        }

        if (Volatile.Read(ref _disposed) != 0) return;
        if (capped)
        {
            Trace.WriteLine($"Photo Organizer camera helper exited (code {exitCode}); not restarting because the consecutive-exit cap was reached.");
            return;
        }
        Trace.WriteLine($"Photo Organizer camera helper exited (code {exitCode}); scheduling restart.");
        ScheduleRestart(restartImmediately);
    }

    private static int SafeExitCode(Process process)
    {
        try { return process.ExitCode; }
        catch { return -1; }
    }

    private void ScheduleRestart(bool immediate = false)
    {
        TimeSpan delay;
        int generation;
        lock (_gate)
        {
            if (Volatile.Read(ref _disposed) != 0 || _restartCapReached) return;
            delay = immediate ? TimeSpan.Zero : _restartDelay;
            if (!immediate)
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
            FinishRecovery();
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
