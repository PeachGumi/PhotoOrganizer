using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
[DoNotParallelize]
public sealed class SourceSelectionTests
{
    private sealed class FakeCameraService : ICameraDeviceService
    {
        public bool IsAvailable { get; set; } = true;
        public int CatalogCalls { get; private set; }

        public event Action<CameraDeviceInfo>? DeviceConnected;
        public event Action<string>? DeviceDisconnected
        {
            add { }
            remove { }
        }

        public void SimulateConnect(CameraDeviceInfo info) => DeviceConnected?.Invoke(info);
        public void Start() { }

        public Task<IReadOnlyList<CameraItem>> GetCatalogAsync(string deviceId, CancellationToken cancellationToken)
        {
            CatalogCalls++;
            return Task.FromResult<IReadOnlyList<CameraItem>>([]);
        }

        public Task<CameraDownloadResult> DownloadAsync(
            string deviceId, string itemId, string directory, string fileName, CancellationToken cancellationToken) =>
            throw new NotSupportedException();

        public void Dispose() { }
    }

    private sealed class TestVolumeProvider : IStorageVolumeProvider
    {
        private readonly List<MountedVolumeInfo> _volumes = [];

        public void AddVolume(string root, string fingerprint, string device)
        {
            _volumes.Add(new MountedVolumeInfo(
                PathSafety.Normalize(root), fingerprint, true, false, device));
        }

        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() => _volumes.ToArray();

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            var normalized = PathSafety.Normalize(path);
            return _volumes
                .Where(volume => PathSafety.IsSameOrDescendant(normalized, volume.RootPath, PathComparison))
                .OrderByDescending(volume => volume.RootPath.Length)
                .FirstOrDefault();
        }
    }

    private sealed class TestEjectService : IStorageEjectService
    {
        public bool IsSupported => false;
        public StorageEjectResult Eject(MountedVolumeInfo volume) => throw new NotSupportedException();
    }

    private sealed class Environment : IDisposable
    {
        private readonly string _root;

        public Environment()
        {
            _root = Directory.CreateTempSubdirectory("photo-organizer-source-").FullName;
            DestinationPath = Path.Combine(_root, "destination");
            Directory.CreateDirectory(DestinationPath);
            CardRoot = Path.Combine(_root, "card");
            Directory.CreateDirectory(Path.Combine(CardRoot, "DCIM", "100CAM"));
        }

        public string DestinationPath { get; }
        public string CardRoot { get; }
        public FakeCameraService Camera { get; } = new();
        public TestVolumeProvider Provider { get; private set; } = null!;
        public StorageSessionTracker Sessions { get; private set; } = null!;

        public MainWindowViewModel CreateViewModel()
        {
            // Card and destination live on distinct volumes with distinct physical
            // devices, exactly like the real workflow requires: the scan pipeline
            // rejects a destination that shares the card's storage.
            Provider = new TestVolumeProvider();
            Provider.AddVolume(CardRoot, "card-volume", "card-device");
            Provider.AddVolume(DestinationPath, "destination-volume", "destination-device");
            Sessions = new StorageSessionTracker(Provider);
            var roots = new CameraCardRootResolver(Provider);
            return new MainWindowViewModel(
                Provider,
                Sessions,
                roots,
                new TestEjectService(),
                new TestPreferencesStore(new AppPreferences(DestinationPath, [".arw"])),
                Camera,
                new CameraStagingStore(Path.Combine(_root, "staging")));
        }

        public void WriteMediaFile()
        {
            File.WriteAllBytes(Path.Combine(CardRoot, "DCIM", "100CAM", "photo.jpg"), [1, 2, 3, 4]);
        }

        public void Dispose()
        {
            try { if (Directory.Exists(_root)) Directory.Delete(_root, recursive: true); } catch { }
        }
    }

    private static readonly CameraDeviceInfo TestDevice =
        new("dev-1", "TEST GR", "SN-1", null, CameraTransport.Usb);

    [TestMethod]
    public void InitialState_SdIsTheSelectedSource()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        Assert.IsTrue(viewModel.IsSdImportSource);
        Assert.IsFalse(viewModel.IsCameraImportSource);
        Assert.IsTrue(viewModel.ShowStartButton);
    }

    [TestMethod]
    public void CameraConnect_WithoutSd_AutoSelectsCameraSource()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.InvokeHandleCameraConnected(TestDevice);

        Assert.IsTrue(viewModel.IsCameraImportSource,
            "A newly connected camera must become the source while no SD card is selected.");
        Assert.AreEqual(0, environment.Camera.CatalogCalls, "Connecting must never start an import.");
    }

    [TestMethod]
    public async Task CameraConnect_WithScannedSd_KeepsSdSource()
    {
        using var environment = new Environment();
        environment.WriteMediaFile();
        using var viewModel = environment.CreateViewModel();

        var scan = await viewModel.ScanCardAsync(environment.CardRoot, autoDetected: true);
        Assert.IsTrue(scan?.IsReady);

        viewModel.InvokeHandleCameraConnected(TestDevice);

        Assert.IsFalse(viewModel.IsCameraImportSource,
            "An SD card already in play must keep the source when a camera appears.");
    }

    [TestMethod]
    public async Task ScanCompletion_ReassertsSdSource()
    {
        using var environment = new Environment();
        environment.WriteMediaFile();
        using var viewModel = environment.CreateViewModel();

        viewModel.InvokeHandleCameraConnected(TestDevice);
        Assert.IsTrue(viewModel.IsCameraImportSource);

        var scan = await viewModel.ScanCardAsync(environment.CardRoot);
        Assert.IsTrue(scan?.IsReady);
        Assert.IsFalse(viewModel.IsCameraImportSource,
            "An inserted SD card must auto-select the SD source once its scan is published.");
    }

    [TestMethod]
    public void ManualSwitch_UpdatesBothSourceProperties()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.IsCameraImportSource = true;
        Assert.IsTrue(viewModel.IsCameraImportSource);
        Assert.IsFalse(viewModel.IsSdImportSource);

        viewModel.IsSdImportSource = true;
        Assert.IsTrue(viewModel.IsSdImportSource);
        Assert.IsFalse(viewModel.IsCameraImportSource);
    }

    [TestMethod]
    public async Task CameraImport_LocksSourceSwitching()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        // An empty catalog import still passes through the busy window synchronously
        // up to the catalog fetch; lock the busy state by starting a real import.
        viewModel.EventName = "テスト撮影";
        viewModel.InvokeHandleCameraConnected(TestDevice);
        Assert.IsTrue(viewModel.IsCameraImportSource);

        var import = viewModel.StartSelectedImportAsync();
        // The fake catalog is empty, so the import finishes fast; the assertion only
        // needs the selection to be stable for the duration of the busy window.
        while (viewModel.IsBusy)
        {
            Assert.IsTrue(viewModel.IsCameraImportSource);
            viewModel.IsSdImportSource = true;
            Assert.IsTrue(viewModel.IsCameraImportSource,
                "Switching sources must be rejected while an import runs.");
            await Task.Delay(5);
        }

        await import;
    }

    [TestMethod]
    public async Task StartSelectedImport_RoutesToCameraWhenCameraSelected()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.EventName = "テスト撮影";
        viewModel.InvokeHandleCameraConnected(TestDevice);
        Assert.IsTrue(viewModel.IsCameraImportSource);

        await viewModel.StartSelectedImportAsync();

        Assert.AreEqual(1, environment.Camera.CatalogCalls,
            "The unified start button must run the camera import for the camera source.");
    }

    [TestMethod]
    public void ImportBlockReason_NoSd_NoCamera_ExplainsMissingSource()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        Assert.AreEqual("SDカードが挿入されていません", viewModel.ImportBlockReason);
        Assert.IsTrue(viewModel.HasImportBlockReason);
        Assert.IsFalse(viewModel.CanImport);
    }

    [TestMethod]
    public void ImportBlockReason_CameraSelectedWithoutCamera_ExplainsMissingCamera()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.EventName = "テスト撮影";
        viewModel.IsCameraImportSource = true;

        Assert.AreEqual("カメラが接続されていません", viewModel.ImportBlockReason);
        Assert.IsFalse(viewModel.CanImport);
    }

    [TestMethod]
    public void ImportBlockReason_EventNameMissing_IsExplained()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.InvokeHandleCameraConnected(TestDevice);
        Assert.IsTrue(viewModel.HasConnectedCameras);

        Assert.AreEqual("イベント名が未入力です", viewModel.ImportBlockReason);
    }

    [TestMethod]
    public async Task CameraSource_DoesNotApplySdProximityValidation()
    {
        using var environment = new Environment();
        environment.WriteMediaFile();
        using var viewModel = environment.CreateViewModel();

        var scan = await viewModel.ScanCardAsync(environment.CardRoot);
        Assert.IsTrue(scan?.IsReady);

        // Destination inside the card is rejected for the SD source…
        viewModel.DestinationPath = environment.CardRoot;
        viewModel.EventName = "テスト撮影";
        Assert.IsTrue(viewModel.HasInputValidationError);
        StringAssert.Contains(viewModel.InputValidationMessage, "SDカード自身");

        // …but the camera import never reads the card, so the SD-only proximity rule
        // must not block it.
        viewModel.IsCameraImportSource = true;
        Assert.IsFalse(viewModel.HasInputValidationError);

        viewModel.IsSdImportSource = true;
        Assert.IsTrue(viewModel.HasInputValidationError,
            "Switching back to SD must re-apply the proximity rule.");
    }

    [TestMethod]
    public async Task CameraSource_HidesSdSafetyPanelWithoutClearingIt()
    {
        using var environment = new Environment();
        environment.WriteMediaFile();
        using var viewModel = environment.CreateViewModel();

        var scan = await viewModel.ScanCardAsync(environment.CardRoot);
        Assert.IsTrue(scan?.IsReady);
        Assert.IsTrue(viewModel.ShowSafetyPanel);

        viewModel.IsCameraImportSource = true;
        Assert.IsFalse(viewModel.ShowSafetyPanel,
            "The SD safety panel must stay out of the camera flow.");

        viewModel.IsSdImportSource = true;
        Assert.IsTrue(viewModel.ShowSafetyPanel,
            "Switching back to SD must restore the exact safety state.");
    }

    [TestMethod]
    public void CameraImportAvailable_PublicSurfaceUnchanged()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();
        environment.Camera.IsAvailable = false;

        using var viewModel2 = environment.CreateViewModel();
        // The fake is shared: IsAvailable=false now. CanImportFromCamera stays false.
        Assert.IsFalse(viewModel2.CanImportFromCamera);
    }

    [TestMethod]
    public void CameraHeadline_ExplainsMissingCameraWhenSelected()
    {
        using var environment = new Environment();
        using var viewModel = environment.CreateViewModel();

        viewModel.IsCameraImportSource = true;

        Assert.AreEqual("USBケーブルでカメラを接続してください", viewModel.WorkflowHeadline);
    }
}
