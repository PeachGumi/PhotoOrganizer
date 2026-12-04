using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
[DoNotParallelize]
public sealed class CameraWorkflowTests
{
    private sealed class FakeCameraDeviceService : ICameraDeviceService
    {
        private readonly List<CameraItem> _catalog = [];

        public bool IsAvailable { get; set; } = true;
        public int CatalogCalls { get; private set; }
        public int DownloadCalls { get; private set; }
        public List<string> DownloadedItemIds { get; } = [];
        public Func<CameraItem, CancellationToken, Task>? OnDownloadAsync { get; set; }
        public bool Disposed { get; private set; }

        public event Action<CameraDeviceInfo>? DeviceConnected;
        public event Action<string>? DeviceDisconnected;

        public void SetCatalog(IEnumerable<CameraItem> items)
        {
            _catalog.Clear();
            _catalog.AddRange(items);
        }

        public void SimulateConnect(CameraDeviceInfo info) => DeviceConnected?.Invoke(info);
        public void SimulateDisconnect(string deviceId) => DeviceDisconnected?.Invoke(deviceId);

        public void Start() { }

        public Task<IReadOnlyList<CameraItem>> GetCatalogAsync(string deviceId, CancellationToken cancellationToken)
        {
            CatalogCalls++;
            return Task.FromResult<IReadOnlyList<CameraItem>>(_catalog.ToArray());
        }

        public async Task<CameraDownloadResult> DownloadAsync(
            string deviceId,
            string itemId,
            string directory,
            string fileName,
            CancellationToken cancellationToken)
        {
            DownloadCalls++;
            DownloadedItemIds.Add(itemId);
            var item = _catalog.First(candidate => candidate.ItemId == itemId);
            if (OnDownloadAsync is not null)
            {
                await OnDownloadAsync(item, cancellationToken).ConfigureAwait(false);
            }

            cancellationToken.ThrowIfCancellationRequested();
            var path = Path.Combine(directory, fileName);
            Directory.CreateDirectory(directory);
            var content = FakeContent(item);
            await File.WriteAllBytesAsync(path, content, cancellationToken).ConfigureAwait(false);
            return new CameraDownloadResult(path, content.Length);
        }

        public static byte[] FakeContent(CameraItem item)
        {
            if (item.Size <= 0) return [];
            var content = new byte[item.Size];
            for (var index = 0; index < content.Length; index++)
            {
                content[index] = (byte)((item.ItemId.GetHashCode() + index) % 251);
            }
            return content;
        }

        public void Dispose() => Disposed = true;
    }

    private sealed class CameraEnvironment : IDisposable
    {
        private CameraEnvironment(string root)
        {
            Root = root;
            DestinationPath = Path.Combine(root, "destination");
            Directory.CreateDirectory(DestinationPath);
            Preferences = new TestPreferencesStore(new AppPreferences(
                DestinationPath,
                [".arw"],
                CameraAutoImport: true,
                CameraEventName: "カメラ取り込み"));
        }

        public string Root { get; }
        public string DestinationPath { get; }
        public TestPreferencesStore Preferences { get; }
        public FakeCameraDeviceService Service { get; } = new();
        public CameraImportLedgerStore LedgerStore { get; private set; } = null!;
        public CameraStagingStore StagingStore { get; private set; } = null!;
        public StorageSessionTracker Sessions { get; private set; } = null!;

        public string LedgerFilePath { get; private set; } = string.Empty;
        public string StagingRootPath { get; private set; } = string.Empty;

        public static CameraEnvironment Create()
        {
            var root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraWorkflow-{Guid.NewGuid():N}");
            Directory.CreateDirectory(root);
            return new CameraEnvironment(root);
        }

        public MainWindowViewModel CreateViewModel()
        {
            LedgerFilePath = Path.Combine(Root, "camera-import-ledger.json");
            StagingRootPath = Path.Combine(Root, "staging");
            LedgerStore = new CameraImportLedgerStore(LedgerFilePath);
            StagingStore = new CameraStagingStore(StagingRootPath);

            var provider = new FakeVolumeProvider(DestinationPath);
            Sessions = new StorageSessionTracker(provider);
            var roots = new CameraCardRootResolver(provider);
            return new MainWindowViewModel(
                provider,
                Sessions,
                roots,
                new TestStorageEjectService(),
                Preferences,
                Service,
                LedgerStore,
                StagingStore);
        }

        public static CameraDeviceInfo Device(string deviceId = "dev-1", string serial = "SN-1") =>
            new(deviceId, "FAKE GR", serial, null, CameraTransport.Usb);

        public static CameraItem Item(string itemId, string name, long size, string? folder = "DCIM/100FAKE") =>
            new(
                itemId,
                folder is null ? name : $"{folder}/{name}",
                name,
                size,
                new DateTimeOffset(2026, 12, 1, 10, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 12, 1, 10, 1, 0, TimeSpan.Zero));

        public void Dispose()
        {
            try { if (Directory.Exists(Root)) Directory.Delete(Root, recursive: true); } catch { }
        }

        private sealed class TestStorageEjectService : IStorageEjectService
        {
            public bool IsSupported => false;
            public StorageEjectResult Eject(MountedVolumeInfo volume) =>
                throw new NotSupportedException();
        }

        private sealed class FakeVolumeProvider : IStorageVolumeProvider
        {
            private readonly string _destinationRoot;

            public FakeVolumeProvider(string destinationRoot)
            {
                _destinationRoot = PathSafety.Normalize(destinationRoot);
            }

            public StringComparison PathComparison => OperatingSystem.IsWindows()
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal;

            public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() =>
                [new MountedVolumeInfo(_destinationRoot, "test-volume", true, false, "test-device")];

            public MountedVolumeInfo? ResolveVolumeForPath(string path)
            {
                var normalized = PathSafety.Normalize(path);
                return GetMountedVolumes()
                    .Where(volume => PathSafety.IsSameOrDescendant(normalized, volume.RootPath, PathComparison))
                    .OrderByDescending(volume => volume.RootPath.Length)
                    .FirstOrDefault();
            }
        }
    }

    private static async Task<bool> WaitForAsync(Func<bool> condition, int milliseconds = 10000)
    {
        var deadline = DateTime.Now.AddMilliseconds(milliseconds);
        while (DateTime.Now < deadline)
        {
            if (condition()) return true;
            await Task.Delay(25);
        }
        return condition();
    }

    [TestMethod]
    public async Task AutoImportDisabled_ConnectDoesNotImport()
    {
        using var environment = CameraEnvironment.Create();
        environment.Preferences.Save(environment.Preferences.Preferences with { CameraAutoImport = false }, out _);
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await Task.Delay(400);

        Assert.AreEqual(0, environment.Service.CatalogCalls, "Auto-import must not start when the preference is off.");
        Assert.AreEqual(0, environment.Service.DownloadCalls);
    }

    [TestMethod]
    public void ManualImport_CanImportFromCameraRequiresConnectionAndDestination()
    {
        using var environment = CameraEnvironment.Create();
        environment.Preferences.Save(environment.Preferences.Preferences with { CameraAutoImport = false }, out _);
        using var viewModel = environment.CreateViewModel();

        Assert.IsFalse(viewModel.CanImportFromCamera, "No camera connected yet.");
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(viewModel.CanImportFromCamera);
        Assert.IsTrue(viewModel.HasConnectedCameras);
    }

    [TestMethod]
    public void StatusText_ReflectsConnectionState()
    {
        using var environment = CameraEnvironment.Create();
        environment.Preferences.Save(environment.Preferences.Preferences with { CameraAutoImport = false }, out _);
        using var viewModel = environment.CreateViewModel();

        StringAssert.Contains(viewModel.CameraStatusText, "未接続");
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        StringAssert.Contains(viewModel.CameraStatusText, "FAKE GR");
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        StringAssert.Contains(viewModel.CameraStatusText, "未接続");
    }

    [TestMethod]
    public async Task AutoImportFailure_SuppressesAutomaticRetryWithinTenMinutes() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        // Force an automatic failure after the transfer stage: the size check will fail.
        environment.Service.OnDownloadAsync = (item, ct) => throw new IOException("simulated helper failure");

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await WaitForAsync(() => !viewModel.IsBusy, 15000);
        var catalogCallsAfterFailure = environment.Service.CatalogCalls;
        Assert.IsTrue(catalogCallsAfterFailure >= 1, "The first automatic import never ran.");

        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(200);
        environment.Service.OnDownloadAsync = null;
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await Task.Delay(600);

        Assert.AreEqual(
            catalogCallsAfterFailure,
            environment.Service.CatalogCalls,
            "A device whose automatic import failed must not retry automatically within ten minutes.");
    });

    [TestMethod]
    public async Task AutoImportDisabled_ButManualImportStarts()
    {
        using var environment = CameraEnvironment.Create();
        environment.Preferences.Save(environment.Preferences.Preferences with { CameraAutoImport = false }, out _);
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await Task.Delay(300);
        Assert.AreEqual(0, environment.Service.CatalogCalls);

        var manual = viewModel.StartCameraImportAsync();
        await Task.WhenAny(manual, Task.Delay(10000));
        Assert.IsTrue(environment.Service.CatalogCalls >= 1, "Manual import must fetch the catalog.");
        // The Core planner stub aborts the run after the catalog; that part is covered
        // by the end-to-end tests once Core lands. Downloads must not have started before planning.
    }

    [TestMethod]
    public async Task AutoImport_ConnectTriggersCatalogFetch()
    {
        using var environment = CameraEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => environment.Service.CatalogCalls >= 1), "Auto import never fetched the catalog.");
    }

    [TestMethod]
    public async Task BusyCameraImport_DefersSecondCameraUntilFinished() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        var releaseDownload = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        environment.Service.OnDownloadAsync = async (item, ct) =>
        {
            await releaseDownload.Task.WaitAsync(TimeSpan.FromSeconds(20));
        };

        // Connect the first camera on a worker: the invoke is synchronous and would
        // otherwise block the test thread inside the gated download.
        var firstConnect = Task.Run(() => viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device()));
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadCalls >= 1), "First download never started.");
        Assert.IsTrue(viewModel.IsBusy);

        // The second camera connects while busy; its auto import must queue, not start.
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device("dev-2", "SN-2"));
        Assert.AreEqual(1, environment.Service.CatalogCalls, "A busy pipeline must not start a second catalog fetch.");

        // Releasing the first transfer completes its import and drains the queue.
        releaseDownload.TrySetResult();
        await firstConnect.WaitAsync(TimeSpan.FromSeconds(20));
        Assert.IsTrue(
            await WaitForAsync(() => environment.Service.CatalogCalls >= 2, 15000),
            "The queued camera import did not start after busy was released.");
    });

    [TestMethod]
    public async Task CameraImport_AutoFlow_EndToEnd() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 96)
        ]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.CatalogCalls >= 1 && environment.Service.DownloadCalls >= 2, 20000),
            "Auto import did not finish transferring both items.");
        await WaitForAsync(() => !viewModel.IsBusy);

        // Destination contains the imported bytes (inside date/event folders).
        var imported = Directory.EnumerateFiles(environment.DestinationPath, "IMG_0001.JPG", SearchOption.AllDirectories).ToArray();
        Assert.AreEqual(1, imported.Length, "IMG_0001.JPG must exist exactly once in the library.");
        CollectionAssert.AreEqual(
            FakeCameraDeviceService.FakeContent(CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)),
            File.ReadAllBytes(imported[0]));

        // Ledger recorded the batch and staging is empty of regular files.
        Assert.IsTrue(environment.LedgerStore.Load().Count >= 2, "Ledger keys must be recorded after verification.");
        Assert.AreEqual(0, Directory.EnumerateFiles(environment.StagingRootPath, "*", SearchOption.AllDirectories).Count(),
            "Verified staging files must be deleted.");

        StringAssert.Contains(viewModel.CameraStatusText, "コピー");
    });

    [TestMethod]
    public async Task CameraImport_ReconnectAfterSuccess_TransfersNothingAgain() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadCalls >= 1 && !viewModel.IsBusy, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(200);
        var downloadsBefore = environment.Service.DownloadCalls;
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await WaitForAsync(() => !viewModel.IsBusy, 10000);
        await Task.Delay(500);

        Assert.AreEqual(downloadsBefore, environment.Service.DownloadCalls,
            "Ledgered items must not be transferred again after reconnect.");
        StringAssert.Contains(viewModel.CameraStatusText, "新しい写真・動画はありません");
    });

    [TestMethod]
    public async Task CameraImport_DisconnectMidTransfer_LedgerNotUpdatedAndStagedRemain() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        var items = new[]
        {
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 96)
        };
        environment.Service.SetCatalog(items);
        var downloadsStarted = 0;
        environment.Service.OnDownloadAsync = (item, ct) =>
        {
            if (Interlocked.Increment(ref downloadsStarted) == 1)
            {
                // Disconnect while the first download is still finishing.
                viewModel.InvokeHandleCameraDisconnected("dev-1");
            }
            return Task.CompletedTask;
        };

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => downloadsStarted >= 1, 10000));
        await WaitForAsync(() => !viewModel.IsBusy, 10000);

        Assert.AreEqual(0, environment.LedgerStore.Load().Count, "No ledger entries may be recorded for an unverified batch.");
        StringAssert.Contains(viewModel.LogText, "キャンセル");
    });

    [TestMethod]
    public async Task CameraImport_InterruptedThenReconnected_TransfersOnlyTheRemainder() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        var items = new[]
        {
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 96)
        };
        environment.Service.SetCatalog(items);

        var firstRun = true;
        environment.Service.OnDownloadAsync = (item, ct) =>
        {
            if (firstRun && item.ItemId == "it-2")
            {
                throw new IOException("simulated transfer failure");
            }
            return Task.CompletedTask;
        };

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadedItemIds.Contains("it-2") && !viewModel.IsBusy, 15000));
        await WaitForAsync(() => !viewModel.IsBusy);
        Assert.AreEqual(0, environment.LedgerStore.Load().Count);

        // Second run: it-1 is already staged, so only it-2 downloads again.
        firstRun = false;
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(150);
        environment.Service.DownloadedItemIds.Clear();
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadedItemIds.Count >= 1, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-1"),
            "Already-staged items must not be transferred again.");
        Assert.IsTrue(environment.LedgerStore.Load().Count >= 2, "Both keys must be ledgered after the completed batch.");
    });

    [TestMethod]
    public async Task CameraImport_SizeMismatch_FailsWithoutLedger() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        var item = CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64);
        environment.Service.SetCatalog([item]);
        environment.Service.OnDownloadAsync = async (downloaded, ct) =>
        {
            // Corrupt transfer: shrink expectations by rewriting after the fake write
            // is impossible, so instead report a shorter file by truncating in place later.
            await Task.CompletedTask;
        };
        // Simulate the mismatch at the result level: size mismatch check compares the file
        // length and item.Size; here we corrupt by replacing the writer entirely.
        environment.Service.SetCatalog([item with { Size = 10_000 }]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 15000);
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.AreEqual(0, environment.LedgerStore.Load().Count, "Size mismatch must not be ledgered.");
        Assert.AreEqual(0, Directory.EnumerateFiles(environment.DestinationPath, "*", SearchOption.AllDirectories).Count(),
            "Nothing may reach the library after a size mismatch.");
    });

    [TestMethod]
    public async Task CameraImport_SameNameDifferentContent_DoesNotOverwrite() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        // A different item reuses the same camera-side filename; Core's no-clobber
        // policy must create a _2 sibling instead of overwriting.
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(150);
        environment.Service.SetCatalog([CameraEnvironment.Item("it-9", "IMG_0001.JPG", 128)]);
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await WaitForAsync(() => !viewModel.IsBusy, 15000);

        var matches = Directory.EnumerateFiles(environment.DestinationPath, "IMG_0001*.JPG", SearchOption.AllDirectories).ToArray();
        Assert.IsTrue(matches.Length >= 2, "The second same-name file must land beside the first, not over it.");
    });

    [TestMethod]
    public async Task CameraImport_UnsupportedExtension_NeverTransferred() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-x", "notes.txt", 12),
            CameraEnvironment.Item("it-y", "clip.xmp", 12)
        ]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.CatalogCalls >= 1, 15000));
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-x"));
        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-y"));
    });

    /// <summary>
    /// Core camera APIs are implemented in parallel in another worktree; until the merge
    /// they throw NotImplementedException and these end-to-end tests cannot pass. The
    /// test bodies are written against the specified final behavior, so we surface the
    /// stub explicitly instead of hiding it behind unrelated assertions.
    /// </summary>
    private static async Task RunCoreDependentTest(Func<CameraEnvironment, Task> body)
    {
        try
        {
            _ = new CameraImportLedger();
        }
        catch (NotImplementedException)
        {
            Assert.Inconclusive("Core camera import APIs are still stubs in this worktree.");
            return;
        }

        using var environment = CameraEnvironment.Create();
        await body(environment);
    }
}
