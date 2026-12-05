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
        int maxConsecutiveUnexpectedExits = 3)
    {
        Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", behavior);
        var client = new CameraHelperClient(
            _helperPath,
            static () => true,
            minimumRestartDelay: TimeSpan.FromMilliseconds(100),
            maximumRestartDelay: TimeSpan.FromMilliseconds(200),
            stabilityWindow: TimeSpan.FromSeconds(30),
            maxConsecutiveUnexpectedExits: maxConsecutiveUnexpectedExits,
            catalogResponseTimeout: catalogTimeout ?? TimeSpan.FromMilliseconds(1500));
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

        using var client = CreateTunedClient("crash-loop");
        try
        {
            var connectedCount = 0;
            client.DeviceConnected += _ => Interlocked.Increment(ref connectedCount);
            client.Start();

            Assert.IsTrue(
                WaitFor(() => client.IsRestartCapReached, 10000),
                "A helper that crashes immediately on every start must hit the consecutive-exit cap instead of looping forever.");

            var restartsWhenCapped = Volatile.Read(ref connectedCount);
            Assert.IsTrue(restartsWhenCapped >= 1, "The device should have been seen at least once before the cap.");
            await Task.Delay(1500);
            Assert.AreEqual(restartsWhenCapped, Volatile.Read(ref connectedCount),
                "No further restarts may happen after the cap is reached.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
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
    public async Task RedetectionAfterCrash_MarksSuppressAutomaticImport()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateTunedClient("crash-after-add", maxConsecutiveUnexpectedExits: 30);
        try
        {
            var connected = new List<CameraDeviceInfo>();
            client.DeviceConnected += info => { lock (connected) connected.Add(info); };
            client.Start();

            Assert.IsTrue(WaitFor(() => { lock (connected) return connected.Count >= 2; }, 15000),
                "The device should be announced once before the crash and redetected after the restart.");
            CameraDeviceInfo first, second;
            lock (connected) { first = connected[0]; second = connected[1]; }
            Assert.IsFalse(first.SuppressAutomaticImport,
                "The first-ever detection of a camera is a genuine arrival and must import normally.");
            Assert.IsTrue(second.SuppressAutomaticImport,
                "A camera that reappears only because the helper restarted must not trigger automatic import again.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
    }

    [TestMethod]
    public async Task RedetectionSuppression_IsConsumedByTheSuppressedArrival()
    {
        if (SkipIfUnsupported()) return;

        var marker = Path.Combine(_directory, "twice-add-crashed.marker");
        Environment.SetEnvironmentVariable("FAKE_HELPER_CRASH_MARKER", marker);
        using var client = CreateTunedClient("crash-twice-add", maxConsecutiveUnexpectedExits: 30);
        try
        {
            var connected = new List<CameraDeviceInfo>();
            client.DeviceConnected += info => { lock (connected) connected.Add(info); };
            client.Start();

            Assert.IsTrue(WaitFor(() => { lock (connected) return connected.Count >= 4; }, 15000),
                "Expected: initial add, restart re-add (suppressed), plus the same-session enumeration echo.");
            CameraDeviceInfo second, fourth;
            lock (connected) { second = connected[1]; fourth = connected[3]; }
            Assert.IsTrue(second.SuppressAutomaticImport,
                "The re-announcement caused by the restart itself stays suppressed.");
            Assert.IsFalse(fourth.SuppressAutomaticImport,
                "Once one suppressed arrival was delivered, the redetection key is consumed: " +
                "a camera cannot stay suppressed forever when its physical removal was invisible " +
                "because the helper was down.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
            Environment.SetEnvironmentVariable("FAKE_HELPER_CRASH_MARKER", null);
        }
    }

    [TestMethod]
    public async Task PhysicalRemoveThenReadd_DoesNotSuppress()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateTunedClient("redetect-remove-readd");
        try
        {
            var connected = new List<CameraDeviceInfo>();
            client.DeviceConnected += info => { lock (connected) connected.Add(info); };
            client.Start();

            Assert.IsTrue(WaitFor(() => { lock (connected) return connected.Count >= 2; }, 10000),
                "The helper re-adds the same camera after a physical removal notification.");
            CameraDeviceInfo second;
            lock (connected) second = connected[1];
            Assert.IsFalse(second.SuppressAutomaticImport,
                "A physical unplug/replug cycle is a genuine arrival, not a restart artifact.");
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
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
    emit({""type"": ""ready"", ""version"": ""1""})

    if BEHAVIOR == ""crash-loop"":
        # Announce the camera and die immediately: each restart re-fires deviceAdded,
        # which is exactly the re-import loop this test series guards against.
        emit(DEVICE)
        sys.stdout.flush()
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
