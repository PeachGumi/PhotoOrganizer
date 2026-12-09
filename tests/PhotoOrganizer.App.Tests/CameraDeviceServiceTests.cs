using System.Diagnostics;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
[DoNotParallelize]
public sealed class CameraDeviceServiceTests
{
    private static readonly TimeSpan WaitLimit = TimeSpan.FromSeconds(8);

    [TestMethod]
    public async Task CancelAfterDownloadIsSent_RestartsHelperBeforeNextRequest()
    {
        using var helper = new HelperFixture();
        using var client = helper.CreateClient(cap: 1);
        var original = await GetHelperId(client);
        using var cancellation = new CancellationTokenSource();
        var download = client.DownloadAsync("camera", "item", helper.DirectoryPath, "received", cancellation.Token);
        // The marker is emitted by the helper after it has consumed the request.
        await helper.WaitForMarker("received");
        cancellation.Cancel();
        try
        {
            await download.WaitAsync(WaitLimit);
            Assert.Fail("The sent download must be cancelled.");
        }
        catch (OperationCanceledException exception)
        {
            Assert.AreEqual(cancellation.Token, exception.CancellationToken);
        }

        var replacement = await GetHelperId(client);
        Assert.AreNotEqual(original, replacement);
        Assert.IsFalse(client.IsRestartCapReached);
    }

    [TestMethod]
    public async Task CancellingUnsentOrCompletedRequest_DoesNotRestartHelper()
    {
        using var helper = new HelperFixture();
        using var client = helper.CreateClient();
        using var completed = new CancellationTokenSource();
        var original = await GetHelperId(client, completed.Token);
        completed.Cancel();

        using var unsent = new CancellationTokenSource();
        unsent.Cancel();
        try
        {
            await client.GetCatalogAsync("exit", unsent.Token).WaitAsync(WaitLimit);
            Assert.Fail("A pre-cancelled request must not be sent.");
        }
        catch (OperationCanceledException exception)
        {
            Assert.AreEqual(unsent.Token, exception.CancellationToken);
        }
        Assert.AreEqual(original, await GetHelperId(client));
    }

    [TestMethod]
    public async Task CatalogTimeout_RestartsHelperBeforeNextRequest()
    {
        using var helper = new HelperFixture();
        using var client = helper.CreateClient(catalogTimeout: TimeSpan.FromSeconds(2));
        var original = await GetHelperId(client);
        var exception = await Assert.ThrowsExactlyAsync<IOException>(async () =>
            await client.GetCatalogAsync("hang", CancellationToken.None).WaitAsync(WaitLimit));
        StringAssert.Contains(exception.Message, "期限");
        Assert.AreNotEqual(original, await GetHelperId(client));
    }

    [TestMethod]
    [DataRow(1, "not restarting")]
    [DataRow(2, "scheduling restart")]
    public async Task HelperExit_LogsActualExitCode(int cap, string disposition)
    {
        using var helper = new HelperFixture();
        using var client = helper.CreateClient(cap);
        using var trace = new ExitTraceListener(disposition);
        Trace.Listeners.Add(trace);
        try
        {
            _ = await GetHelperId(client);
            await Assert.ThrowsExactlyAsync<IOException>(async () =>
                await client.GetCatalogAsync("exit", CancellationToken.None).WaitAsync(WaitLimit));
            StringAssert.Contains(await trace.Line.Task.WaitAsync(WaitLimit), "code 23");
        }
        finally
        {
            Trace.Listeners.Remove(trace);
        }
    }

    private static async Task<string> GetHelperId(CameraHelperClient client, CancellationToken token = default) =>
        (await client.GetCatalogAsync("camera", token).WaitAsync(WaitLimit)).Single().ItemId;

    private sealed class ExitTraceListener(string disposition) : TraceListener
    {
        public TaskCompletionSource<string> Line { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public override void Write(string? message) { }
        public override void WriteLine(string? message)
        {
            if (message is not null && message.Contains("camera helper exited (code", StringComparison.Ordinal)
                && message.Contains(disposition, StringComparison.Ordinal)) Line.TrySetResult(message);
        }
    }

    private sealed class HelperFixture : IDisposable
    {
        public string DirectoryPath { get; } = Path.Combine(Path.GetTempPath(), $"CameraHelperTests-{Guid.NewGuid():N}");
        private readonly string _path;

        public HelperFixture()
        {
            if (!OperatingSystem.IsMacOS() && !OperatingSystem.IsLinux())
                Assert.Inconclusive("This fixture uses a POSIX shell.");
            _path = Path.Combine(DirectoryPath, "helper");
            Directory.CreateDirectory(DirectoryPath);
            File.WriteAllText(_path, Script);
            if (!OperatingSystem.IsWindows())
                File.SetUnixFileMode(_path, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        }

        public CameraHelperClient CreateClient(int cap = 2, TimeSpan? catalogTimeout = null) =>
            new(_path, static () => true, TimeSpan.FromMilliseconds(100), TimeSpan.FromMilliseconds(200),
                TimeSpan.FromSeconds(30), cap, catalogTimeout ?? WaitLimit);

        public async Task WaitForMarker(string name)
        {
            using var timer = new CancellationTokenSource(WaitLimit);
            while (!File.Exists(Path.Combine(DirectoryPath, name)))
                await Task.Delay(20, timer.Token);
        }

        public void Dispose() => Directory.Delete(DirectoryPath, recursive: true);

        // Commands are JSON Lines with compact serialization. The fake uses its PID
        // as an item ID so each catalog tells us which live helper actually answered.
        private const string Script = """
            #!/bin/sh
            while IFS= read -r line; do
                rid=${line#*\"requestId\":}
                rid=${rid%%[!0-9]*}
                case "$line" in
                    *'"cmd":"download"'*)
                        : > "${0%/*}/received"
                        while IFS= read -r ignored; do :; done
                        exit 0 ;;
                    *'"deviceId":"hang"'*)
                        while IFS= read -r ignored; do :; done
                        exit 0 ;;
                    *'"deviceId":"exit"'*) exit 23 ;;
                    *) printf '{"type":"catalog","requestId":%s,"items":[{"itemId":"%s","path":"DCIM/IMG.JPG","name":"IMG.JPG","size":3}]}\n' "$rid" "$$" ;;
                esac
            done
            """;
    }
}
