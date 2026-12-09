using System.Security.Cryptography;
using System.Text;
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
        /// <summary>When set, the fake writes this many fewer bytes than the catalog size (truncated transfer).</summary>
        public int TruncateBytes { get; set; }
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
            if (TruncateBytes > 0) content = content[..Math.Max(0, content.Length - TruncateBytes)];
            await File.WriteAllBytesAsync(path, content, cancellationToken).ConfigureAwait(false);
            return new CameraDownloadResult(path, content.Length);
        }

        public static byte[] FakeContent(CameraItem item)
        {
            if (item.Size <= 0) return [];
            var content = new byte[item.Size];
            // Keep fixture bytes stable across test hosts and avoid spuriously
            // making unrelated same-size items byte-identical.
            var digest = SHA256.HashData(Encoding.UTF8.GetBytes(item.ItemId));
            for (var offset = 0; offset < content.Length; offset += digest.Length)
            {
                digest.AsSpan(0, Math.Min(digest.Length, content.Length - offset)).CopyTo(content.AsSpan(offset));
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
                [".arw"]));
        }

        public string Root { get; }
        public string DestinationPath { get; }
        public TestPreferencesStore Preferences { get; }
        public FakeCameraDeviceService Service { get; } = new();
        public CameraStagingStore StagingStore { get; private set; } = null!;
        public StorageSessionTracker Sessions { get; private set; } = null!;
        internal FakeVolumeProvider VolumeProvider { get; private set; } = null!;

        public string StagingRootPath { get; private set; } = string.Empty;

        public static CameraEnvironment Create()
        {
            var root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraWorkflow-{Guid.NewGuid():N}");
            Directory.CreateDirectory(root);
            return new CameraEnvironment(root);
        }

        public MainWindowViewModel CreateViewModel()
        {
            StagingRootPath = Path.Combine(Root, "staging");
            StagingStore = new CameraStagingStore(StagingRootPath);

            // Staging and destination share one volume, as with the real internal-SSD
            // staging folder and a local destination library.
            var provider = new FakeVolumeProvider(Root);
            VolumeProvider = provider;
            Sessions = new StorageSessionTracker(provider);
            var roots = new CameraCardRootResolver(provider);
            return new MainWindowViewModel(
                provider,
                Sessions,
                roots,
                new TestStorageEjectService(),
                Preferences,
                Service,
                StagingStore);
        }

        public static CameraDeviceInfo Device(string deviceId = "dev-1", string serial = "SN-1") =>
            new(deviceId, "FAKE GR", serial, null, CameraTransport.Usb);

        public static CameraItem Item(
            string itemId,
            string name,
            long size,
            string? folder = "DCIM/100FAKE",
            DateTimeOffset? created = null,
            DateTimeOffset? modified = null) =>
            new(
                itemId,
                folder is null ? name : $"{folder}/{name}",
                name,
                size,
                created ?? new DateTimeOffset(2026, 12, 1, 10, 0, 0, TimeSpan.Zero),
                modified ?? new DateTimeOffset(2026, 12, 1, 10, 1, 0, TimeSpan.Zero));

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

        internal sealed class FakeVolumeProvider : IStorageVolumeProvider
        {
            private readonly string _destinationRoot;

            public FakeVolumeProvider(string destinationRoot)
            {
                _destinationRoot = PathSafety.Normalize(destinationRoot);
            }

            /// <summary>Thread ids of every GetMountedVolumes call, for the UI-thread offload probe.</summary>
            public List<int> GetMountedVolumesThreadIds { get; } = [];
            private readonly object _threadIdLock = new();

            public int[] SnapshotThreadIds()
            {
                lock (_threadIdLock) return GetMountedVolumesThreadIds.ToArray();
            }

            public StringComparison PathComparison => OperatingSystem.IsWindows()
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal;

            public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
            {
                lock (_threadIdLock) GetMountedVolumesThreadIds.Add(Environment.CurrentManagedThreadId);
                return [new MountedVolumeInfo(_destinationRoot, "test-volume", true, false, "test-device")];
            }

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

    /// <summary>Connects a camera and confirms nothing started, then starts the manual import.</summary>
    private static async Task ConnectAndStartManually(
        MainWindowViewModel viewModel,
        FakeCameraDeviceService service,
        CameraDeviceInfo? device = null)
    {
        var catalogCallsBefore = service.CatalogCalls;
        viewModel.InvokeHandleCameraConnected(device ?? CameraEnvironment.Device());
        Assert.AreEqual(catalogCallsBefore, service.CatalogCalls,
            "Connecting a camera must never start an import by itself.");
        await viewModel.StartCameraImportAsync();
    }

    [TestMethod]
    public async Task Connect_NeverStartsImport()
    {
        using var environment = CameraEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "テスト撮影";

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await Task.Delay(400);

        Assert.AreEqual(0, environment.Service.CatalogCalls,
            "Connecting a camera must never fetch the catalog on its own; import is manual-only.");
        Assert.AreEqual(0, environment.Service.DownloadCalls);
        StringAssert.Contains(viewModel.CameraStatusText, "接続中");
        StringAssert.Contains(viewModel.CameraStatusText, "FAKE GR");
        Assert.IsTrue(viewModel.CameraCardStatusText.StartsWith("接続中", StringComparison.Ordinal), viewModel.CameraCardStatusText);
        Assert.IsTrue(viewModel.CanImportFromCamera,
            "The manual「カメラから取り込む」button must be enabled once a camera is connected.");
    }

    [TestMethod]
    public async Task ManualImport_EmptyEventName_DoesNotStartAndPrompts()
    {
        using var environment = CameraEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
        await Task.Delay(300);

        Assert.AreEqual(0, environment.Service.CatalogCalls,
            "Camera import must not start when the event name is empty, same as the SD card path.");
        Assert.AreEqual(0, environment.Service.DownloadCalls);
        Assert.IsFalse(viewModel.IsBusy);
        StringAssert.Contains(viewModel.CameraDetailText, "イベント名を入力してください");
        StringAssert.Contains(viewModel.LogText, "イベント名を入力してください");

        // Entering a name unblocks the very same button press.
        viewModel.EventName = "テスト撮影";
        await viewModel.StartCameraImportAsync();
        Assert.IsTrue(await WaitForAsync(() => environment.Service.CatalogCalls >= 1),
            "The manual import must fetch the catalog once an event name is set.");
    }

    [TestMethod]
    public async Task ManualImport_WhitespaceEventName_DoesNotStart()
    {
        using var environment = CameraEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "   ";

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
        await Task.Delay(300);

        Assert.AreEqual(0, environment.Service.CatalogCalls);
        Assert.AreEqual(0, environment.Service.DownloadCalls);
    }

    [TestMethod]
    public void ManualImport_CanImportFromCameraRequiresConnectionAndDestination()
    {
        using var environment = CameraEnvironment.Create();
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
        using var viewModel = environment.CreateViewModel();

        StringAssert.Contains(viewModel.CameraStatusText, "未接続");
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        StringAssert.Contains(viewModel.CameraStatusText, "FAKE GR");
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        StringAssert.Contains(viewModel.CameraStatusText, "未接続");
    }

    [TestMethod]
    public async Task ManualImport_StartsWhenButtonPressed()
    {
        using var environment = CameraEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "テスト撮影";

        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await Task.Delay(300);
        Assert.AreEqual(0, environment.Service.CatalogCalls);

        var manual = viewModel.StartCameraImportAsync();
        await Task.WhenAny(manual, Task.Delay(10000));
        Assert.IsTrue(environment.Service.CatalogCalls >= 1, "Manual import must fetch the catalog.");
    }

    [TestMethod]
    public async Task CameraImport_ManualFlow_EndToEnd() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 96)
        ]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.CatalogCalls >= 1 && environment.Service.DownloadCalls >= 2, 20000),
            "Manual import did not finish transferring both items.");
        await WaitForAsync(() => !viewModel.IsBusy);

        // Destination contains the imported bytes (inside date/event folders).
        var imported = Directory.EnumerateFiles(environment.DestinationPath, "IMG_0001.JPG", SearchOption.AllDirectories).ToArray();
        Assert.AreEqual(1, imported.Length, "IMG_0001.JPG must exist exactly once in the library.");
        CollectionAssert.AreEqual(
            FakeCameraDeviceService.FakeContent(CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)),
            File.ReadAllBytes(imported[0]));

        Assert.AreEqual(0, Directory.EnumerateFiles(environment.StagingRootPath, "*", SearchOption.AllDirectories).Count(),
            "Verified staging files must be deleted.");

        StringAssert.Contains(viewModel.CameraDetailText, "コピー");
    });

    [TestMethod]
    public async Task CameraImport_ReconnectAfterSuccess_RetransfersButNeverDuplicatesInDestination() => await RunCoreDependentTest(async environment =>
    {
        // No original hash is available over USB/MTP, so a reconnect cannot prove an item
        // was already imported: it is transferred again (documented safety tradeoff), and
        // the library's SHA-256 dedup alone must prevent destination duplicates.
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadCalls >= 1 && !viewModel.IsBusy, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(200);
        var downloadsBefore = environment.Service.DownloadCalls;
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadCalls > downloadsBefore && !viewModel.IsBusy, 20000),
            "Reconnect must transfer again: ledger-based permanent skipping no longer exists.");
        await WaitForAsync(() => !viewModel.IsBusy);

        var copies = Directory.EnumerateFiles(environment.DestinationPath, "IMG_0001*.JPG", SearchOption.AllDirectories).ToArray();
        Assert.AreEqual(1, copies.Length,
            "Retransfer of identical content must not create duplicates or overwrite; SHA-256 dedup decides.");
        Assert.IsFalse(viewModel.CameraDetailText.Contains("取り込み済み"),
            "The 'all already imported' claim must never be shown.");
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
        viewModel.EventName = "テスト撮影";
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

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => downloadsStarted >= 1, 10000));
        await WaitForAsync(() => !viewModel.IsBusy, 10000);

        Assert.AreEqual(0, Directory.EnumerateFiles(environment.DestinationPath, "*", SearchOption.AllDirectories).Count(),
            "Nothing may reach the library after a mid-transfer disconnect.");
        StringAssert.Contains(viewModel.LogText, "キャンセル");
    });

    [TestMethod]
    public async Task CameraImport_InterruptedThenReconnected_RetransfersWithoutDestinationDuplicates() => await RunCoreDependentTest(async environment =>
    {
        // Old behavior reused same-size staged leftovers; that shortcut is gone because a
        // size match cannot prove content identity. After interruption everything is
        // transferred again into a fresh staging root, and recovery correctness rests on:
        // no destination duplicates, no overwrites, interrupted residue never scanned.
        using var viewModel = environment.CreateViewModel();
        var items = new[]
        {
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 96)
        };
        environment.Service.SetCatalog(items);
        viewModel.EventName = "テスト撮影";

        var firstRun = true;
        environment.Service.OnDownloadAsync = (item, ct) =>
        {
            if (firstRun && item.ItemId == "it-2")
            {
                throw new IOException("simulated transfer failure");
            }
            return Task.CompletedTask;
        };

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadedItemIds.Contains("it-2") && !viewModel.IsBusy, 15000));
        await WaitForAsync(() => !viewModel.IsBusy);
        Assert.AreEqual(0, Directory.EnumerateFiles(environment.DestinationPath, "*", SearchOption.AllDirectories).Count(),
            "The interrupted batch must not reach the library.");
        var residueCount = Directory.EnumerateFiles(environment.StagingRootPath, "*", SearchOption.AllDirectories).Count();
        Assert.IsTrue(residueCount >= 1, "Interrupted transfer residue stays on disk (never deleted wholesale).");

        // Second run: BOTH items download again; it-1 must not be "reused" from residue.
        firstRun = false;
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(150);
        environment.Service.DownloadedItemIds.Clear();
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadedItemIds.Count >= 2, 20000),
            "Both items must be transferred again; staging leftovers are never reused." + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        CollectionAssert.AreEquivalent(new[] { "it-1", "it-2" }, environment.Service.DownloadedItemIds.ToArray(), viewModel.LogText);
        foreach (var name in new[] { "IMG_0001.JPG", "IMG_0002.JPG" })
        {
            var matches = Directory.EnumerateFiles(environment.DestinationPath, name, SearchOption.AllDirectories).ToArray();
            Assert.AreEqual(1, matches.Length, $"{name} must exist exactly once in the library: no duplicates, no overwrite.");
        }
        Assert.AreEqual(0, Directory.EnumerateFiles(environment.StagingRootPath, "*", SearchOption.AllDirectories).Count(),
            "First-run residue must be cleaned at the second import start, and the completed batch is removed file by file.");
    });

    [TestMethod]
    public async Task CameraImport_SizeMismatch_FailsWithoutLedger() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        var item = CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64);
        environment.Service.SetCatalog([item]);
        environment.Service.TruncateBytes = 8;
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 15000);
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.AreEqual(0, Directory.EnumerateFiles(environment.DestinationPath, "*", SearchOption.AllDirectories).Count(),
            "Nothing may reach the library after a size mismatch.");
    });

    [TestMethod]
    public async Task CameraImport_SameNameDifferentContent_DoesNotOverwrite() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        // A different item reuses the same camera-side filename; Core's no-clobber
        // policy must create a _2 sibling instead of overwriting.
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(150);
        environment.Service.SetCatalog([CameraEnvironment.Item("it-9", "IMG_0001.JPG", 128)]);
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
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
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.CatalogCalls >= 1, 15000));
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-x"));
        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-y"));
    });

    [TestMethod]
    public async Task CameraImport_InterruptedResidue_NeverReusedAndCleanedAtNextImportStart() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 64),
            CameraEnvironment.Item("it-3", "IMG_0003.JPG", 64)
        ]);
        viewModel.EventName = "テスト撮影";

        // Run 1: it-3 fails, so it-1/it-2 remain as residue in their batch root.
        var failThird = true;
        environment.Service.OnDownloadAsync = (item, ct) =>
            failThird && item.ItemId == "it-3" ? throw new IOException("simulated transfer failure") : Task.CompletedTask;
        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => environment.Service.DownloadedItemIds.Contains("it-3") && !viewModel.IsBusy, 15000));

        var residueFiles = Directory.EnumerateFiles(environment.StagingRootPath, "*", SearchOption.AllDirectories).ToArray();
        Assert.IsTrue(residueFiles.Length >= 2, "it-1/it-2 residue must exist after the interrupted run.");

        // Run 2: everything is transferred again (residue is never scanned or reused).
        // The import start is the only point where no transfer is in flight, so the
        // device's abandoned batch roots are deleted there instead of piling up forever.
        failThird = false;
        viewModel.InvokeHandleCameraDisconnected("dev-1");
        await Task.Delay(150);
        environment.Service.DownloadedItemIds.Clear();
        viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
        await viewModel.StartCameraImportAsync();
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadedItemIds.Count >= 3, 20000),
            "All three items must be transferred again; residue is never reused." + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        CollectionAssert.AreEquivalent(new[] { "it-1", "it-2", "it-3" }, environment.Service.DownloadedItemIds.ToArray(), viewModel.LogText);
        foreach (var residue in residueFiles)
        {
            Assert.IsFalse(File.Exists(residue), $"Interrupted residue must be deleted at the next import start: {residue}");
        }
        StringAssert.Contains(viewModel.LogText, "ステージング残滓");
        foreach (var name in new[] { "IMG_0001.JPG", "IMG_0002.JPG", "IMG_0003.JPG" })
        {
            Assert.AreEqual(1, Directory.EnumerateFiles(environment.DestinationPath, name, SearchOption.AllDirectories).Count(),
                $"{name}: exactly one copy in the library.");
        }
    });

    [TestMethod]
    public async Task CameraImport_MultipleBatches_AllFilesLandInSingleEventFolderWithOldestDate() => await RunCoreDependentTest(async environment =>
    {
        // The byte limit forces three one-file batches. Capture dates straddle two days,
        // so a per-batch date resolution would split one import into two event folders —
        // the real-hardware bug (478 files split across 2026-11-28 / 2026-12-04). One
        // import must produce exactly one event folder, keyed by the oldest capture date
        // of the whole import. The UTC times stay on the same local date under every
        // plausible test-machine timezone (±12h), so the mtime fallback keys are exact.
        var older = new DateTimeOffset(2026, 11, 28, 10, 0, 0, TimeSpan.Zero);
        var newer = new DateTimeOffset(2026, 12, 4, 10, 0, 0, TimeSpan.Zero);
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 100, created: older, modified: older),
            CameraEnvironment.Item("it-2", "IMG_0002.JPG", 100, created: newer, modified: newer),
            CameraEnvironment.Item("it-3", "IMG_0003.JPG", 100, created: newer, modified: newer)
        ]);
        viewModel.CameraMaxBatchBytes = 150;
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 3, 20000),
            "All three batched items must be transferred." + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        var eventFolders = Directory
            .EnumerateDirectories(environment.DestinationPath, "*_テスト撮影", SearchOption.AllDirectories)
            .ToArray();
        Assert.AreEqual(1, eventFolders.Length,
            $"One import must produce exactly one event folder regardless of batching: {string.Join(" | ", eventFolders)}");
        StringAssert.Contains(eventFolders[0].Replace('\\', '/'), "2026-11-28",
            "The event folder must be keyed by the oldest capture date of the whole import.");
        foreach (var name in new[] { "IMG_0001.JPG", "IMG_0002.JPG", "IMG_0003.JPG" })
        {
            Assert.AreEqual(1, Directory.EnumerateFiles(eventFolders[0], name, SearchOption.AllDirectories).Count(),
                $"{name} must exist exactly once inside the single event folder.");
        }
    });

    /// <summary>
    /// Seeds the destination library with the exact bytes the fake camera would transfer
    /// for <paramref name="item"/>, so the SHA-256 backup lookup treats it as already backed up.
    /// </summary>
    private static void SeedDestinationCopy(CameraEnvironment environment, CameraItem item, string seedName)
    {
        var path = Path.Combine(environment.DestinationPath, seedName);
        File.WriteAllBytes(path, FakeCameraDeviceService.FakeContent(item));
    }

    [TestMethod]
    public async Task CameraImport_DuplicatesInBatch_DoNotShiftEventFolderDate() => await RunCoreDependentTest(async environment =>
    {
        // A card still holds an old already-imported photo next to a new one. The event
        // folder must be keyed by the NEW copy's capture date; the backed-up duplicate
        // must not pull the folder back to its own older date. Times stay on the same
        // local date under every plausible test-machine timezone (±12h).
        var oldDate = new DateTimeOffset(2026, 11, 1, 10, 0, 0, TimeSpan.Zero);
        var newDate = new DateTimeOffset(2026, 12, 5, 10, 0, 0, TimeSpan.Zero);
        var oldItem = CameraEnvironment.Item("it-old", "IMG_old.JPG", 100, created: oldDate, modified: oldDate);
        var newItem = CameraEnvironment.Item("it-new", "IMG_new.JPG", 100, created: newDate, modified: newDate);
        SeedDestinationCopy(environment, oldItem, "preexisting_old.JPG");
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([oldItem, newItem]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 2, 20000),
            "Both items must be transferred. " + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        var eventFolders = Directory
            .EnumerateDirectories(environment.DestinationPath, "*_テスト撮影", SearchOption.AllDirectories)
            .ToArray();
        Assert.AreEqual(1, eventFolders.Length,
            $"Exactly one event folder must be created: {string.Join(" | ", eventFolders)}");
        StringAssert.Contains(eventFolders[0].Replace('\\', '/'), "2026-12-05",
            "The event folder must be keyed by the new copy's capture date, not the already-backed-up duplicate's older date.");
        Assert.AreEqual(1, Directory.EnumerateFiles(eventFolders[0], "IMG_new.JPG", SearchOption.AllDirectories).Count(),
            "The new photo must land in the event folder keyed by its own capture date.");
    });

    [TestMethod]
    public void FakeCameraContent_DistinctSameSizeItemsDoNotBecomeDuplicates()
    {
        var payloads = Enumerable.Range(0, 1024)
            .Select(i => CameraEnvironment.Item($"it-{i}", "IMG.JPG", 100))
            .Select(item => Convert.ToHexString(FakeCameraDeviceService.FakeContent(item)))
            .ToArray();

        Assert.AreEqual(payloads.Length, payloads.Distinct(StringComparer.Ordinal).Count());
    }

    [TestMethod]
    public async Task CameraImport_LeadingDuplicateOnlyBatches_EventFolderKeyedByFirstNewCopy() => await RunCoreDependentTest(async environment =>
    {
        // The leading batches contain only already-imported photos; new media first
        // appears in a later batch, and the trailing batch is again duplicates only.
        // The single event folder must be keyed by the first new copy's date, and the
        // completion text must keep pointing at that folder even though the last batch
        // copied nothing new.
        var d1Date = new DateTimeOffset(2026, 11, 1, 10, 0, 0, TimeSpan.Zero);
        var d2Date = new DateTimeOffset(2026, 11, 2, 10, 0, 0, TimeSpan.Zero);
        var newDate = new DateTimeOffset(2026, 12, 5, 10, 0, 0, TimeSpan.Zero);
        var d3Date = new DateTimeOffset(2026, 12, 6, 10, 0, 0, TimeSpan.Zero);
        var d1 = CameraEnvironment.Item("it-d1", "IMG_d1.JPG", 100, created: d1Date, modified: d1Date);
        var d2 = CameraEnvironment.Item("it-d2", "IMG_d2.JPG", 100, created: d2Date, modified: d2Date);
        var n1 = CameraEnvironment.Item("it-n1", "IMG_n1.JPG", 100, created: newDate, modified: newDate);
        var n2 = CameraEnvironment.Item("it-n2", "IMG_n2.JPG", 100, created: newDate, modified: newDate);
        var d3 = CameraEnvironment.Item("it-d3", "IMG_d3.JPG", 100, created: d3Date, modified: d3Date);
        SeedDestinationCopy(environment, d1, "preexisting_d1.JPG");
        SeedDestinationCopy(environment, d2, "preexisting_d2.JPG");
        SeedDestinationCopy(environment, d3, "preexisting_d3.JPG");
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([d1, d2, n1, n2, d3]);
        viewModel.CameraMaxBatchBytes = 150;
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 5, 20000),
            "All five batched items must be transferred. " + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        var eventFolders = Directory
            .EnumerateDirectories(environment.DestinationPath, "*_テスト撮影", SearchOption.AllDirectories)
            .ToArray();
        Assert.AreEqual(1, eventFolders.Length,
            $"One import must produce exactly one event folder regardless of batching: {string.Join(" | ", eventFolders)}");
        StringAssert.Contains(eventFolders[0].Replace('\\', '/'), "2026-12-05",
            "The event folder must be keyed by the first new copy's capture date, never by a duplicate-only leading batch.");
        foreach (var name in new[] { "IMG_n1.JPG", "IMG_n2.JPG" })
        {
            Assert.AreEqual(1, Directory.EnumerateFiles(eventFolders[0], name, SearchOption.AllDirectories).Count(),
                $"{name} must exist exactly once inside the single event folder. {viewModel.LogText}");
        }
        StringAssert.Contains(viewModel.CameraDetailText.Replace('\\', '/'), "2026-12-05_テスト撮影",
            "The completion text must keep pointing at the real event folder even though the final batch copied nothing new.");
    });

    [TestMethod]
    public async Task CameraImport_AllBatchesDuplicates_NoEventFolderCreated() => await RunCoreDependentTest(async environment =>
    {
        // Everything on the card is already backed up: no new event folder may appear at all.
        var d1Date = new DateTimeOffset(2026, 11, 1, 10, 0, 0, TimeSpan.Zero);
        var d2Date = new DateTimeOffset(2026, 12, 5, 10, 0, 0, TimeSpan.Zero);
        var d1 = CameraEnvironment.Item("it-d1", "IMG_d1.JPG", 100, created: d1Date, modified: d1Date);
        var d2 = CameraEnvironment.Item("it-d2", "IMG_d2.JPG", 100, created: d2Date, modified: d2Date);
        SeedDestinationCopy(environment, d1, "preexisting_d1.JPG");
        SeedDestinationCopy(environment, d2, "preexisting_d2.JPG");
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([d1, d2]);
        viewModel.CameraMaxBatchBytes = 150;
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 2, 20000),
            "Both items must be transferred even though both are duplicates. " + viewModel.LogText);
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.AreEqual(0, Directory
                .EnumerateDirectories(environment.DestinationPath, "*_テスト撮影", SearchOption.AllDirectories)
                .Count(),
            "When every batch is duplicates only, no new event folder may be created.");
        StringAssert.Contains(viewModel.CameraDetailText, "新規コピーなし・既存コピーを検証済み");
        StringAssert.Contains(viewModel.LogText, "新規コピーなし・既存コピーを検証済み");
        StringAssert.Contains(viewModel.LogText, "警告: Skipped 1 file(s) already proven byte-identical");
        Assert.IsFalse(viewModel.CameraDetailText.Contains("、保存先 ", StringComparison.Ordinal));
        Assert.IsFalse(viewModel.LogText.Contains("、保存先 ", StringComparison.Ordinal));
    });

    [TestMethod]
    public async Task CameraImport_FlushOnlyInFirstBatch_IsReportedAfterFullSyncBatch() => await RunCoreDependentTest(async environment =>
    {
        var first = CameraEnvironment.Item("it-1", "IMG_0001.JPG", 100);
        var second = CameraEnvironment.Item("it-2", "IMG_0002.JPG", 101);
        SeedDestinationCopy(environment, first, "existing-flush-only.JPG");
        SeedDestinationCopy(environment, second, "existing-full-sync.JPG");
        using var viewModel = environment.CreateViewModel();
        viewModel.CameraImportCoordinatorOverride = new ImportCoordinator(
            new MediaClassifier([".arw"]), environment.Sessions,
            new CameraCardRootResolver(environment.VolumeProvider), environment.VolumeProvider,
            new MixedDurability());
        environment.Service.SetCatalog([first, second]);
        viewModel.CameraMaxBatchBytes = 150;
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls == 2, 20000),
            viewModel.LogText);
        StringAssert.Contains(viewModel.CameraDetailText, "新規コピーなし・既存コピーを検証済み");
        foreach (var text in new[] { viewModel.CameraDetailText, viewModel.LogText })
        {
            Assert.AreEqual(2, text.Split("F_FULLFSYNC", StringSplitOptions.None).Length,
                "The weaker durability must be reported exactly once.");
            StringAssert.Contains(text, "fsync");
            StringAssert.Contains(text, "保存先ストレージに依存");
        }
    });

    private sealed class MixedDurability : IFileDurabilityService
    {
        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            throw new InvalidOperationException("This fixture must not copy new files.");

        public DurabilityResult EnsureDurable(string filePath) => new(true,
            Level: Path.GetFileName(filePath) == "existing-flush-only.JPG"
                ? DurabilityLevel.FlushOnly
                : DurabilityLevel.FullSync);
    }

    [TestMethod]
    public async Task CameraImport_MovFile_DateFolderUsesCameraModifiedNotTransferTime() => await RunCoreDependentTest(async environment =>
    {
        // Videos carry no EXIF, so date resolution falls back to the file mtime. Without
        // restoring the camera-reported modification time after staging, the staged copy
        // mtime is the transfer time and a GR IV style MOV shot weeks ago lands under the
        // import day. The catalog reports 2026-12-01; anything before today proves the
        // restore happened because the transfer always stamps "now".
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "R0000001.MOV", 64)]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        var imported = Directory.EnumerateFiles(environment.DestinationPath, "R0000001*.MOV", SearchOption.AllDirectories).ToArray();
        Assert.AreEqual(1, imported.Length, "The MOV must exist exactly once in the library.");
        StringAssert.Contains(imported[0].Replace('\\', '/'), "2026-12-01",
            "A video must land in the capture-day folder, not the import-day folder.");
    });

    [TestMethod]
    public async Task CameraImport_AllUnsupported_ReportsNoSupportedMediaExplicitly() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-x", "notes.txt", 12),
            CameraEnvironment.Item("it-y", "clip.xmp", 12)
        ]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.CatalogCalls >= 1, 15000));
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.AreEqual(0, environment.Service.DownloadCalls, "Unsupported items are never transferred.");
        StringAssert.Contains(viewModel.CameraDetailText, "対応する写真・動画はありません");
        StringAssert.Contains(viewModel.CameraDetailText, "対象外 2 件");
        Assert.IsFalse(viewModel.CameraDetailText.Contains("取り込み済み"),
            "The 'all already imported' claim must never be shown.");
    });

    [TestMethod]
    public async Task CameraImport_ZeroSizeAndUnsupported_AreCountedSeparately() => await RunCoreDependentTest(async environment =>
    {
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([
            CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64),
            CameraEnvironment.Item("it-z", "zero.JPG", 0),
            CameraEnvironment.Item("it-x", "notes.txt", 12)
        ]);
        viewModel.EventName = "テスト撮影";

        await ConnectAndStartManually(viewModel, environment.Service);
        Assert.IsTrue(await WaitForAsync(() => !viewModel.IsBusy && environment.Service.DownloadCalls >= 1, 20000));
        await WaitForAsync(() => !viewModel.IsBusy);

        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-z"), "Unusable items are never transferred.");
        Assert.IsFalse(environment.Service.DownloadedItemIds.Contains("it-x"));
        StringAssert.Contains(viewModel.LogText, "対象外の形式をスキップ: 1 件");
        StringAssert.Contains(viewModel.LogText, "不正または処理できない項目をスキップ: 1 件");
        StringAssert.Contains(viewModel.CameraDetailText, "対象外 1 件");
        StringAssert.Contains(viewModel.CameraDetailText, "不正 1 件");
        Assert.IsFalse(viewModel.CameraDetailText.Contains("取り込み済み"));
    });

    [TestMethod]
    public async Task CameraImport_CoordinatorImportRunsOffTheCallerThread() => await RunCoreDependentTest(async environment =>
    {
        // Regression for the live UI freeze: ImportCoordinator.ImportAsync runs a
        // synchronous destination-library scan (DestinationFileIndexer.Build, minutes on
        // a NAS, blocking in Task.WaitAll) before its first await. In the real app every
        // ConfigureAwait(true) continuation of the camera workflow lands back on the UI
        // thread, so invoking ImportAsync inline ran that scan on the UI thread and froze
        // the app. The call must be offloaded exactly like the SD card path: no part of
        // the coordinator import may run on the caller thread. The scan thread is
        // observable through GetMountedVolumes, which the scan's volume guard invokes
        // synchronously. A pumping single-threaded synchronization context reproduces the
        // UI thread's continuation marshalling.
        using var viewModel = environment.CreateViewModel();
        environment.Service.SetCatalog([CameraEnvironment.Item("it-1", "IMG_0001.JPG", 64)]);
        viewModel.EventName = "テスト撮影";
        var callerThreadId = Environment.CurrentManagedThreadId;
        var baselineThreadIds = environment.VolumeProvider.SnapshotThreadIds().Length;

        var context = new PumpingSynchronizationContext();
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(context);
        Task importTask;
        try
        {
            viewModel.InvokeHandleCameraConnected(CameraEnvironment.Device());
            importTask = viewModel.StartCameraImportAsync();

            var deadline = DateTime.Now.AddSeconds(30);
            while (!importTask.IsCompleted && DateTime.Now < deadline)
            {
                context.PumpOne(TimeSpan.FromMilliseconds(250));
            }
        }
        finally
        {
            SynchronizationContext.SetSynchronizationContext(previousContext);
        }

        Assert.IsTrue(importTask.IsCompleted,
            "The import did not finish within the deadline while pumping the caller thread.");
        await importTask.WaitAsync(TimeSpan.FromSeconds(10));

        var threadIds = environment.VolumeProvider.SnapshotThreadIds();
        var importTimeCalls = threadIds.Skip(baselineThreadIds).ToArray();
        Assert.IsTrue(importTimeCalls.Length > 0,
            "The coordinator import must consult the volume provider at least once.");
        Assert.IsFalse(importTimeCalls.Contains(callerThreadId),
            "ImportCoordinator.ImportAsync (including its minutes-long synchronous destination scan) " +
            "must run off the StartCameraImportAsync caller thread; the SD path already offloads it with Task.Run.");
    });

    /// <summary>
    /// Minimal single-threaded synchronization context that mimics the Avalonia UI
    /// thread: Post callbacks queue up and run only while the owning thread pumps.
    /// </summary>
    private sealed class PumpingSynchronizationContext : SynchronizationContext
    {
        private readonly System.Collections.Concurrent.BlockingCollection<(SendOrPostCallback Callback, object? State)> _queue = [];

        public override void Post(SendOrPostCallback d, object? state) => _queue.Add((d, state));

        public void PumpOne(TimeSpan timeout)
        {
            if (_queue.TryTake(out var work, timeout))
            {
                work.Callback(work.State);
            }
        }
    }

    private static async Task RunCoreDependentTest(Func<CameraEnvironment, Task> body)
    {
        using var environment = CameraEnvironment.Create();
        await body(environment);
    }
}
