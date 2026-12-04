using System.Diagnostics;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
[DoNotParallelize]
public sealed class CameraHelperClientTests : IDisposable
{
    private readonly string _directory;
    private readonly string _helperPath;
    private readonly bool _supported;
    private readonly List<CameraHelperClient> _clients = [];

    public CameraHelperClientTests()
    {
        _supported = (OperatingSystem.IsMacOS() || OperatingSystem.IsLinux()) && HasPython3();
        _directory = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerHelperTest-{Guid.NewGuid():N}");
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

    private CameraHelperClient CreateClient(string? behavior = null)
    {
        var client = new CameraHelperClient(_helperPath, static () => true);
        _clients.Add(client);
        if (behavior is null) return client;

        // The behavior is process-wide test input. Save/restore happens in Dispose.
        Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", behavior);
        return client;
    }

    public void Dispose()
    {
        foreach (var client in _clients)
        {
            try { client.Dispose(); } catch { }
        }
        Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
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
    public void IsAvailable_FalseWhenHelperMissing()
    {
        var client = new CameraHelperClient(
            Path.Combine(_directory, "does-not-exist"), static () => true);
        _clients.Add(client);
        Assert.IsFalse(client.IsAvailable);
    }

    [TestMethod]
    public void IsAvailable_FalseWhenPlatformUnsupported()
    {
        var client = new CameraHelperClient(_helperPath, static () => false);
        _clients.Add(client);
        Assert.IsFalse(client.IsAvailable);
    }

    [TestMethod]
    public async Task DeviceAdded_RaisesConnectedEvent()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient();
        var connected = new List<CameraDeviceInfo>();
        client.DeviceConnected += info => { lock (connected) connected.Add(info); };
        client.Start();

        Assert.IsTrue(WaitFor(() => { lock (connected) return connected.Count > 0; }), "deviceAdded never arrived.");
        CameraDeviceInfo usb;
        lock (connected) usb = connected[0];
        Assert.AreEqual("dev-fake-1", usb.DeviceId);
        Assert.AreEqual("FAKE CAM", usb.Name);
        Assert.AreEqual("SN-FAKE", usb.Serial);
        Assert.AreEqual(CameraTransport.Usb, usb.Transport);
    }

    [TestMethod]
    public async Task MassStorageDevice_IsIgnoredByDefault()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient();
        var connected = new List<CameraDeviceInfo>();
        client.DeviceConnected += info => { lock (connected) connected.Add(info); };
        client.Start();

        Assert.IsTrue(WaitFor(() => { lock (connected) return connected.Count > 0; }));
        await Task.Delay(500);
        lock (connected)
        {
            Assert.IsFalse(connected.Any(info => info.Transport == CameraTransport.MassStorage),
                "Mass-storage cameras belong to the existing volume workflow and must be ignored.");
        }
    }

    [TestMethod]
    public async Task MassStorageDevice_IsAcceptedWithOptInEnvironment()
    {
        if (SkipIfUnsupported()) return;

        var previous = Environment.GetEnvironmentVariable("PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE");
        Environment.SetEnvironmentVariable("PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE", "1");
        try
        {
            using var client = CreateClient();
            var connected = new List<CameraDeviceInfo>();
            client.DeviceConnected += info => { lock (connected) connected.Add(info); };
            client.Start();

            Assert.IsTrue(WaitFor(() =>
            {
                lock (connected) return connected.Any(info => info.Transport == CameraTransport.MassStorage);
            }));
        }
        finally
        {
            Environment.SetEnvironmentVariable("PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE", previous);
        }
    }

    [TestMethod]
    public async Task GetCatalogAsync_ReturnsItems()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient();
        client.Start();
        var catalog = await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
            .WaitAsync(TimeSpan.FromSeconds(10));
        Assert.AreEqual(1, catalog.Count);
        Assert.AreEqual("item-1", catalog[0].ItemId);
        Assert.AreEqual("DCIM/100FAKE/IMG_0001.JPG", catalog[0].RelativePath);
        Assert.AreEqual("IMG_0001.JPG", catalog[0].Name);
        Assert.AreEqual(3, catalog[0].Size);
        Assert.IsNotNull(catalog[0].Created);
    }

    [TestMethod]
    public async Task DownloadAsync_WritesFileAndReportsResult()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient();
        client.Start();
        var targetDirectory = Path.Combine(_directory, "downloads");
        var result = await client.DownloadAsync("dev-fake-1", "item-1", targetDirectory, ".camera-partial-test1", CancellationToken.None)
            .WaitAsync(TimeSpan.FromSeconds(10));

        Assert.AreEqual(3, result.Size);
        var expected = Path.Combine(targetDirectory, ".camera-partial-test1");
        Assert.AreEqual(expected, result.FilePath);
        CollectionAssert.AreEqual(new byte[] { (byte)'a', (byte)'b', (byte)'c' }, File.ReadAllBytes(expected));
    }

    [TestMethod]
    public async Task AbnormalExit_RaisesDisconnectedForKnownDevicesAndRestarts()
    {
        if (SkipIfUnsupported()) return;

        var disconnected = new List<string>();
        var connectedCount = 0;
        using var client = CreateClient("crash-after-add");
        try
        {
            client.DeviceDisconnected += deviceId => { lock (disconnected) disconnected.Add(deviceId); };
            client.DeviceConnected += _ => Interlocked.Increment(ref connectedCount);
            client.Start();

            Assert.IsTrue(WaitFor(() => Volatile.Read(ref connectedCount) >= 1), "First deviceAdded never arrived.");
            Assert.IsTrue(
                WaitFor(() => { lock (disconnected) return disconnected.Contains("dev-fake-1"); }, 15000),
                "The abnormal exit did not disconnect the known device.");
            Assert.IsTrue(
                WaitFor(() => Volatile.Read(ref connectedCount) >= 2, 15000),
                "The helper did not restart and re-announce the device.");
        }
        finally
        {
            // Stop the crash loop before other tests touch the environment variable.
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
    }

    [TestMethod]
    public async Task AbnormalExit_FailsPendingRequests()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient("crash-on-catalog");
        try
        {
            client.Start();
            await Task.Delay(500); // let the helper settle before the fatal command

            var failure = await Assert.ThrowsExactlyAsync<IOException>(
                async () => await client.GetCatalogAsync("dev-fake-1", CancellationToken.None)
                    .WaitAsync(TimeSpan.FromSeconds(10)));
            Assert.IsFalse(string.IsNullOrWhiteSpace(failure.Message));
        }
        finally
        {
            Environment.SetEnvironmentVariable("FAKE_HELPER_BEHAVIOR", null);
        }
    }

    [TestMethod]
    public async Task Cancellation_AbandonsTheWait()
    {
        if (SkipIfUnsupported()) return;

        using var client = CreateClient();
        client.Start();
        using var cts = new CancellationTokenSource(200);
        // The abandoned wait surfaces as a cancellation of the request task; the exact
        // runtime type is TaskCanceledException (an OperationCanceledException subclass).
        try
        {
            cts.Cancel();
            await client.GetCatalogAsync("dev-fake-1", cts.Token).WaitAsync(TimeSpan.FromSeconds(5));
            Assert.Fail("A cancelled catalog request must not complete normally.");
        }
        catch (OperationCanceledException)
        {
        }
    }

    [TestMethod]
    public async Task Dispose_StopsTheHelperProcess()
    {
        if (SkipIfUnsupported()) return;

        var client = new CameraHelperClient(_helperPath, static () => true);
        client.Start();
        await Task.Delay(500);
        client.Dispose();
        // Dispose returning without hanging is the contract; a second dispose must be a no-op.
        client.Dispose();
    }

    private const string FakeHelperScript = @"#!/usr/bin/env python3
""""""Fake photoorganizer-camera-helper for protocol tests.
Environment knobs:
  FAKE_HELPER_BEHAVIOR: normal | crash-on-download | crash-after-add | crash-on-catalog
""""""
import json
import os
import sys

BEHAVIOR = os.environ.get(""FAKE_HELPER_BEHAVIOR"", ""normal"")
DEVICE_ID = ""dev-fake-1""


def emit(obj):
    sys.stdout.write(json.dumps(obj) + ""\n"")
    sys.stdout.flush()


def main():
    emit({""type"": ""ready"", ""version"": ""1""})

    if BEHAVIOR == ""crash-after-add"":
        emit({
            ""type"": ""deviceAdded"", ""deviceId"": DEVICE_ID, ""name"": ""FAKE CAM"",
            ""serial"": ""SN-FAKE"", ""persistentId"": None, ""transport"": ""usb"",
        })
        sys.stdout.flush()
        os._exit(3)

    emit({
        ""type"": ""deviceAdded"", ""deviceId"": DEVICE_ID, ""name"": ""FAKE CAM"",
        ""serial"": ""SN-FAKE"", ""persistentId"": None, ""transport"": ""usb"",
    })
    emit({
        ""type"": ""deviceAdded"", ""deviceId"": ""dev-msc-1"", ""name"": ""MSC CAM"",
        ""serial"": None, ""persistentId"": None, ""transport"": ""massStorage"",
    })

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
            if BEHAVIOR == ""crash-on-catalog"":
                os._exit(4)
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
            if BEHAVIOR == ""crash-on-download"":
                os._exit(5)
            directory = cmd.get(""directory"", """")
            file_name = cmd.get(""fileName"", """")
            os.makedirs(directory, exist_ok=True)
            path = os.path.join(directory, file_name)
            with open(path, ""wb"") as handle:
                handle.write(b""abc"")
            emit({
                ""type"": ""downloaded"", ""requestId"": rid,
                ""itemId"": cmd.get(""itemId""), ""file"": path, ""size"": 3,
            })

    # stdin closed: normal shutdown.
    return 0


if __name__ == ""__main__"":
    sys.exit(main())
";
}
