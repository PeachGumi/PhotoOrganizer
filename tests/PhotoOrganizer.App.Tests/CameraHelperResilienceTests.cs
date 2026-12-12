using System.Diagnostics;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

/// <summary>
/// Abnormal-path integration tests for <see cref="CameraHelperClient"/> using a python
/// fake helper: crash loops, hung catalogs, malformed catalog payloads and helper-restart
/// redetection. Timing knobs are injected through the internal test constructor.
/// </summary>
[TestClass]
[DoNotParallelize]
public sealed class CameraHelperResilienceTests : IDisposable
{
    private static readonly TimeSpan RetirementTestBound = TimeSpan.FromSeconds(10);
    private static readonly TimeSpan ShortRetirementTimeout = TimeSpan.FromMilliseconds(500);
    private static readonly TimeSpan LongRetirementTimeout = TimeSpan.FromMinutes(1);
    private const string DeviceId = "dev-fake-1";

    private readonly string _directory;
    private readonly string _helperPath;
    private readonly bool _supported;
    private readonly List<CameraHelperClient> _clients = [];

    public CameraHelperResilienceTests()
    {
        _supported = (OperatingSystem.IsMacOS() || OperatingSystem.IsLinux()) && HasPython3();
        _directory = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerResilienceTest-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_directory);
        _helperPath = Path.Combine(_directory, "fake_camera_helper.py");
        File.WriteAllText(_helperPath, FakeHelperScript);
        if (!OperatingSystem.IsWindows())
        {
            File.SetUnixFileMode(_helperPath,
                UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        }
    }

    private static bool HasPython3()
    {
        try
        {
            using var process = Process.Start(new ProcessStartInfo
            {
                FileName = "python3",
                Arguments = "--version",
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            });
            if (process is null) return false;
            process.WaitForExit(5000);
            return process.ExitCode == 0;
        }
        catch
        {
            return false;
        }
    }

    private bool SkipIfUnsupported()
    {
        if (!_supported)
        {
            Assert.Inconclusive("python3 is unavailable or the platform is unsupported.");
            return true;
        }
        return false;
    }

    /// <summary>Tight restart timings so a crash loop converges in about a second.</summary>
    private CameraHelperClient CreateTunedClient(
        string behavior,
        TimeSpan? catalogTimeout = null,
        int maxConsecutiveUnexpectedExits = 3,
        Action<Process>? killHelperProcess = null,
        TimeSpan? retirementTimeout = null)
    {
        Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", behavior);
        var client = new CameraHelperClient(
            _helperPath,
            static () => true,
            minimumRestartDelay: TimeSpan.FromMilliseconds(100),
            maximumRestartDelay: TimeSpan.FromMilliseconds(200),
            stabilityWindow: TimeSpan.FromSeconds(30),
            maxConsecutiveUnexpectedExits: maxConsecutiveUnexpectedExits,
            catalogResponseTimeout: catalogTimeout ?? TimeSpan.FromMilliseconds(1500),
            killHelperProcess: killHelperProcess,
            retirementTimeout: retirementTimeout);
        _clients.Add(client);
        return client;
    }

    public void Dispose()
    {
        foreach (var client in _clients)
        {
            try { client.Dispose(); } catch { }
        }
        Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD", null);
        Environment.SetEnvironmentVariable("FAKE_HELPER_CRASH_MARKER", null);
        try { if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true); } catch { }
    }

    private static bool WaitFor(Func<bool> condition, int milliseconds = 10000)
    {
        var deadline = DateTime.Now.AddMilliseconds(milliseconds);
        while (DateTime.Now < deadline)
        {
            if (condition()) return true;
            Thread.Sleep(25);
        }
        return condition();
    }

    [TestMethod]
    public async Task CrashLoop_RestartingStopsAfterConsecutiveExitCap()
    {
        if (SkipIfUnsupported()) return;

        const int restartCap = 3;
        var markerPath = Path.Combine(_directory, "crash-loop-starts");
        Environment.SetEnvironmentVariable("FAKE_HELPER_CRASH_MARKER", markerPath);
        try
        {
            using var client = CreateTunedClient("crash-loop", maxConsecutiveUnexpectedExits: restartCap);
            client.Start();

            Assert.IsTrue(
                WaitFor(() => client.IsRestartCapReached, 10000),
                "A helper that crashes immediately on every start must hit the consecutive-exit cap instead of looping forever.");

            Assert.AreEqual(restartCap, File.ReadAllLines(markerPath).Length,
                "The helper must start exactly as many times as the consecutive-exit cap.");
            await Task.Delay(1500); // Longer than the maximum restart delay.
            Assert.AreEqual(restartCap, File.ReadAllLines(markerPath).Length,
                "No further restarts may happen after the cap is reached.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
            Environment.SetEnvironmentVariable("FAKE_HELPER_CRASH_MARKER", null);
            File.Delete(markerPath);
        }
    }

    [TestMethod]
    public async Task CrashLoop_PendingAndNewRequestsFailInsteadOfHanging()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateTunedClient("crash-loop");
        try
        {
            client.Start();
            Assert.IsTrue(WaitFor(() => client.IsRestartCapReached, 10000));
            var failure = await Assert.ThrowsExactlyAsync<IOException>(
                async () => await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                    .WaitAsync(TimeSpan.FromSeconds(5)));
            Assert.IsFalse(string.IsNullOrWhiteSpace(failure.Message));
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
    }

    [TestMethod]
    public async Task CatalogResponseTimesOut_WhenHelperNeverAnswers()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateTunedClient("hang-on-catalog", catalogTimeout: TimeSpan.FromMilliseconds(1200));
        try
        {
            client.Start();
            await Task.Delay(400); // let the helper settle past deviceAdded

            var failure = await Assert.ThrowsExactlyAsync<IOException>(
                async () => await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                    .WaitAsync(TimeSpan.FromSeconds(8)));
            Assert.IsFalse(string.IsNullOrWhiteSpace(failure.Message),
                "A catalog request the helper never answers must fail with a deadline error, not wait forever.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
    }

    [TestMethod]
    public async Task SlowDownload_IsNotKilledByCatalogDeadline()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateTunedClient("slow-download", catalogTimeout: TimeSpan.FromMilliseconds(1000));
        client.Start();
        await Task.Delay(400);
        var directory = Path.Combine(_directory, "slow");
        Directory.CreateDirectory(directory);

        var result = await client.DownloadAsync("dev-fake-1", "item-1", directory, "IMG_0001.JPG", CancellationToken.None)
            .WaitAsync(TimeSpan.FromSeconds(10));

        Assert.AreEqual(3, result.Size, "A transfer slower than the catalog deadline must still complete.");
    }

    [TestMethod]
    public async Task MalformedCatalog_MissingItemsMember_ThrowsInsteadOfEmptySuccess()
    {
        if (SkipIfUnsupported()) return;
        Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD", "{\"type\":\"catalog\",\"requestId\":RID}");

        using var client = CreateTunedClient("normal");
        try
        {
            client.Start();
            await Assert.ThrowsExactlyAsync<IOException>(
                async () => await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                    .WaitAsync(TimeSpan.FromSeconds(8)));
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
            Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD", null);
        }
    }

    [TestMethod]
    public async Task MalformedCatalog_BadEntries_ThrowsInsteadOfEmptySuccess()
    {
        if (SkipIfUnsupported()) return;
        // itemId missing on the only entry: before the fix this was silently dropped and
        // reported as a successful scan of zero items.
        Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD",
            "{\"type\":\"catalog\",\"requestId\":RID,\"items\":[{\"path\":\"DCIM/100/A.JPG\",\"size\":3}]}");

        using var client = CreateTunedClient("normal");
        try
        {
            client.Start();
            await Assert.ThrowsExactlyAsync<IOException>(
                async () => await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                    .WaitAsync(TimeSpan.FromSeconds(8)));
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
            Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD", null);
        }
    }

    [TestMethod]
    public async Task EmptyCatalog_ValidItemsArray_StillSucceeds()
    {
        if (SkipIfUnsupported()) return;
        Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD",
            "{\"type\":\"catalog\",\"requestId\":RID,\"items\":[]}");

        using var client = CreateTunedClient("normal");
        try
        {
            client.Start();
            var catalog = await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                .WaitAsync(TimeSpan.FromSeconds(8));
            Assert.AreEqual(0, catalog.Count, "An honest empty catalog must stay a success.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
            Environment.SetEnvironmentVariable("FAKE_HELPER_CATALOG_PAYLOAD", null);
        }
    }

    [TestMethod]
    public async Task FailedKill_FaultsRecoveryWithoutReadmittingToOldHelper()
    {
        if (SkipIfUnsupported()) return;
        var killStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var releaseKill = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var client = CreateTunedClient("retirement", killHelperProcess: _ =>
        {
            killStarted.SetResult();
            releaseKill.Task.WaitAsync(RetirementTestBound).GetAwaiter().GetResult();
            throw new IOException("Injected kill failure.");
        }, retirementTimeout: LongRetirementTimeout);
        using var cancellation = new CancellationTokenSource();
        var (original, peer) = StartRetirementRequests(client, cancellation.Token);
        try
        {
            cancellation.Cancel();
            await killStarted.Task.WaitAsync(RetirementTestBound);
            var waiting = RequestDownload(client);
            Assert.IsFalse(waiting.IsCompleted);
            releaseKill.SetResult();

            await Assert.ThrowsExactlyAsync<TaskCanceledException>(() => original.WaitAsync(RetirementTestBound));
            var failure = await ExpectRecoveryFailure(waiting);
            Assert.AreEqual("Injected kill failure.", failure.InnerException?.Message);
            await ExpectRecoveryFailure(peer);
            await ExpectRecoveryFailure(RequestDownload(client));
            AssertFirstHelperOnly();
        }
        finally
        {
            releaseKill.TrySetResult();
        }
    }

    [TestMethod]
    public async Task MissingExitNotification_FaultsRecoveryAtDeadline()
    {
        if (SkipIfUnsupported()) return;
        using var client = CreateTunedClient("retirement", killHelperProcess: _ => { },
            retirementTimeout: ShortRetirementTimeout);
        using var cancellation = new CancellationTokenSource();
        var (original, peer) = StartRetirementRequests(client, cancellation.Token);

        cancellation.Cancel();
        var waiting = RequestDownload(client);
        await Assert.ThrowsExactlyAsync<TaskCanceledException>(() => original.WaitAsync(RetirementTestBound));
        await ExpectRecoveryFailure(waiting);
        await ExpectRecoveryFailure(peer);
        await ExpectRecoveryFailure(RequestDownload(client));
        AssertFirstHelperOnly();

        await Task.Run(client.Dispose).WaitAsync(RetirementTestBound);
        await Assert.ThrowsExactlyAsync<ObjectDisposedException>(() => RequestDownload(client).WaitAsync(RetirementTestBound));
        AssertFirstHelperOnly();
    }

    [TestMethod]
    public async Task LateOldHelperExit_UsesNormalRestartAfterRecoveryTimeout()
    {
        if (SkipIfUnsupported()) return;
        var killTarget = new TaskCompletionSource<Process>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var client = CreateTunedClient("retirement", catalogTimeout: TimeSpan.FromSeconds(2),
            killHelperProcess: process => killTarget.SetResult(process), retirementTimeout: ShortRetirementTimeout);
        var original = client.GetCatalogAsync(DeviceId, CancellationToken.None);
        var retiring = await killTarget.Task.WaitAsync(RetirementTestBound);
        var responseTimeout = await Assert.ThrowsExactlyAsync<IOException>(() => original.WaitAsync(RetirementTestBound));
        var recoveryTimeout = await ExpectRecoveryFailure(RequestDownload(client));
        Assert.AreNotEqual(responseTimeout.Message, recoveryTimeout.Message);
        Assert.IsFalse(retiring.HasExited);
        CollectionAssert.AreEqual(new[] { "1" }, File.ReadAllLines(LaunchMarker));
        CollectionAssert.AreEqual(new[] { "1:1" }, File.ReadAllLines(WriteMarker));

        retiring.Kill();
        await AssertReplacementAnswers(client, "1:1", "2:3");
    }

    [TestMethod]
    public async Task ExitBeforeRetirementDeadline_AdmitsWaitingRequestToReplacement()
    {
        if (SkipIfUnsupported()) return;
        var killTarget = new TaskCompletionSource<Process>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var client = CreateTunedClient("retirement", killHelperProcess: process => killTarget.SetResult(process),
            retirementTimeout: LongRetirementTimeout);
        using var cancellation = new CancellationTokenSource();
        var (original, peer) = StartRetirementRequests(client, cancellation.Token);
        cancellation.Cancel();
        var retiring = await killTarget.Task.WaitAsync(RetirementTestBound);
        var waiting = RequestDownload(client);
        Assert.IsFalse(waiting.IsCompleted);
        AssertFirstHelperOnly();

        retiring.Kill();
        await Assert.ThrowsExactlyAsync<TaskCanceledException>(() => original.WaitAsync(RetirementTestBound));
        await ExpectRecoveryFailure(peer);
        Assert.AreEqual(3L, (await waiting.WaitAsync(RetirementTestBound)).Size);
        await AssertReplacementAnswers(client, "1:1", "1:2", "2:3", "2:4");
    }

    [TestMethod]
    public async Task DisposeBeforeRetirementDeadline_ReleasesPendingAndWaitingRequests()
    {
        if (SkipIfUnsupported()) return;
        using var client = CreateTunedClient("retirement", killHelperProcess: _ => { },
            retirementTimeout: LongRetirementTimeout);
        using var cancellation = new CancellationTokenSource();
        var (original, peer) = StartRetirementRequests(client, cancellation.Token);
        cancellation.Cancel();
        var waiting = RequestDownload(client);
        Assert.IsFalse(waiting.IsCompleted);

        await Task.Run(client.Dispose).WaitAsync(RetirementTestBound);
        await Assert.ThrowsExactlyAsync<TaskCanceledException>(() => original.WaitAsync(RetirementTestBound));
        await Assert.ThrowsExactlyAsync<ObjectDisposedException>(() => peer.WaitAsync(RetirementTestBound));
        await Assert.ThrowsExactlyAsync<ObjectDisposedException>(() => waiting.WaitAsync(RetirementTestBound));
        AssertFirstHelperOnly();
    }

    private string LaunchMarker => Path.Combine(_directory, "retirement-launches");
    private string WriteMarker => Path.Combine(_directory, "retirement-writes");

    private (Task Original, Task Peer) StartRetirementRequests(CameraHelperClient client, CancellationToken token)
    {
        var original = RequestDownload(client, token);
        var peer = RequestDownload(client);
        Assert.IsTrue(WaitFor(() => File.Exists(WriteMarker) && File.ReadAllLines(WriteMarker).Contains("1:2")),
            "Both requests must reach the first helper before retirement.");
        return (original, peer);
    }

    private Task<CameraDownloadResult> RequestDownload(CameraHelperClient client, CancellationToken token = default) =>
        client.DownloadAsync(DeviceId, "item-1", _directory, "fake.jpg", token);

    private static Task<IOException> ExpectRecoveryFailure(Task request) =>
        Assert.ThrowsExactlyAsync<IOException>(() => request.WaitAsync(RetirementTestBound));

    private void AssertFirstHelperOnly()
    {
        CollectionAssert.AreEqual(new[] { "1" }, File.ReadAllLines(LaunchMarker));
        CollectionAssert.AreEqual(new[] { "1:1", "1:2" }, File.ReadAllLines(WriteMarker));
    }

    private async Task AssertReplacementAnswers(CameraHelperClient client, params string[] expectedWrites)
    {
        Assert.IsTrue(WaitFor(() => File.ReadAllLines(LaunchMarker).Contains("2")), "Replacement did not launch.");
        var catalog = await client.GetCatalogAsync(DeviceId, CancellationToken.None).WaitAsync(RetirementTestBound);
        Assert.AreEqual(1, catalog.Count);
        CollectionAssert.AreEqual(new[] { "1", "2" }, File.ReadAllLines(LaunchMarker));
        CollectionAssert.AreEqual(expectedWrites, File.ReadAllLines(WriteMarker));
    }

    private const string FakeHelperScript = @"#!/usr/bin/env python3
""""""Fake photoorganizer-camera-helper for abnormal-path tests.
Environment knobs:
  FAKE_HELPER_BEHAVIOR: normal | crash-loop | crash-after-add | hang-on-catalog | redetect-remove-readd
  FAKE_HELPER_CATALOG_PAYLOAD: JSON template, the literal RID is replaced by the request id.
""""""
import json
import os
import sys
import time

BEHAVIOR = os.environ.get(""FAKE_HELPER_BEHAVIOR"", ""normal"")
PAYLOAD = os.environ.get(""FAKE_HELPER_CATALOG_PAYLOAD"")  # may be None
MARKER = os.environ.get(""FAKE_HELPER_CRASH_MARKER"")  # may be None
DEVICE = {
    ""type"": ""deviceAdded"", ""deviceId"": ""dev-fake-1"", ""name"": ""FAKE CAM"",
    ""serial"": ""SN-FAKE"", ""persistentId"": None, ""transport"": ""usb"",
}


def emit(obj):
    sys.stdout.write(json.dumps(obj) + ""\n"")
    sys.stdout.flush()


def main():
    launch = None
    if BEHAVIOR == ""retirement"":
        folder = os.path.dirname(__file__)
        launches = os.path.join(folder, ""retirement-launches"")
        writes = os.path.join(folder, ""retirement-writes"")
        launch = 2 if os.path.exists(launches) else 1
        with open(launches, ""a"") as handle:
            handle.write(f""{launch}\n"")

    emit({""type"": ""ready"", ""version"": ""1""})

    if BEHAVIOR == ""crash-loop"":
        # Count starts independently of stdout delivery before the process exits.
        if MARKER:
            with open(MARKER, ""a"") as handle:
                handle.write(""started\n"")
                handle.flush()
        os._exit(7)

    if BEHAVIOR == ""crash-after-add"":
        emit(DEVICE)
        sys.stdout.flush()
        os._exit(3)

    if BEHAVIOR == ""crash-twice-add"":
        # First run: announce once and die. After the restart the camera is still
        # physically connected, so the helper re-announces it; enumeration flicker can
        # surface the same camera twice within one session. The restart artifact
        # suppression is consumed by the first re-arrival, so the second announcement
        # of the same camera in the same session must be a genuine arrival again.
        emit(DEVICE)
        sys.stdout.flush()
        if MARKER and not os.path.exists(MARKER):
            with open(MARKER, ""w"") as handle:
                handle.write(""crashed"")
            os._exit(5)
        time.sleep(0.15)
        emit(DEVICE)
        sys.stdout.flush()

    emit(DEVICE)

    if BEHAVIOR == ""redetect-remove-readd"":
        emit({""type"": ""deviceRemoved"", ""deviceId"": ""dev-fake-1""})
        time.sleep(0.2)
        emit(DEVICE)

    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            cmd = json.loads(line)
        except json.JSONDecodeError:
            continue
        rid = cmd.get(""requestId"")
        if launch is not None:
            with open(writes, ""a"") as handle:
                handle.write(f""{launch}:{rid}\n"")
            if launch == 1:
                continue  # Keep draining stdin so any forbidden admission leaves a marker.
        if cmd.get(""cmd"") == ""catalog"":
            if BEHAVIOR == ""hang-on-catalog"":
                # Never answer: simulates a helper stuck inside ImageCaptureCore.
                while True:
                    time.sleep(1)
            if PAYLOAD:
                sys.stdout.write(PAYLOAD.replace(""RID"", str(rid)) + ""\n"")
                sys.stdout.flush()
                continue
            emit({
                ""type"": ""catalog"", ""requestId"": rid, ""deviceId"": cmd.get(""deviceId""),
                ""items"": [
                    {
                        ""itemId"": ""item-1"",
                        ""path"": ""DCIM/100FAKE/IMG_0001.JPG"",
                        ""name"": ""IMG_0001.JPG"",
                        ""size"": 3,
                        ""created"": ""2026-12-05T10:00:00Z"",
                        ""modified"": ""2026-12-05T10:01:00Z"",
                        ""storageHint"": None,
                    }
                ],
            })
        elif cmd.get(""cmd"") == ""download"":
            directory = cmd.get(""directory"", """")
            file_name = cmd.get(""fileName"", """")
            os.makedirs(directory, exist_ok=True)
            path = os.path.join(directory, file_name)
            if BEHAVIOR == ""slow-download"":
                # A large file legitimately takes longer than the catalog deadline.
                time.sleep(2.5)
            with open(path, ""wb"") as handle:
                handle.write(b""abc"")
            emit({
                ""type"": ""downloaded"", ""requestId"": rid,
                ""itemId"": cmd.get(""itemId""), ""file"": path, ""size"": 3,
            })

    return 0


if __name__ == ""__main__"":
    sys.exit(main())
";
}
