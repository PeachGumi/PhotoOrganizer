using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
[DoNotParallelize]
public sealed class CorruptPreferencesStartupTests
{
    [TestMethod]
    public void CorruptSettingsFile_StartsWithDefaultsAndSurfacesNoticeInLogAndStatus()
    {
        using var temp = new TempDirectory();
        var settingsPath = Path.Combine(temp.Path, "settings.json");
        File.WriteAllText(settingsPath, "{ \"DestinationPath\": \"/photos/nas\", truncated");
        var store = new AppPreferencesStore(settingsPath);

        using var viewModel = CreateViewModel(store);

        Assert.AreEqual(AppPreferences.Default.DestinationPath, viewModel.DestinationPath,
            "A corrupt settings file must not import garbage, but the backup keeps the original path recoverable.");
        StringAssert.Contains(viewModel.LogText, "設定ファイルが壊れていたため初期値で起動しました");
        StringAssert.Contains(viewModel.LogText, "退避先: ");
        StringAssert.Contains(viewModel.WorkflowDetail, "設定ファイルが壊れていたため初期値で起動しました");

        var backups = Directory.GetFiles(temp.Path, "settings.json.corrupt-*");
        Assert.AreEqual(1, backups.Length, "The corrupt settings must be quarantined exactly once.");
        StringAssert.Contains(viewModel.LogText, backups[0]);
        Assert.IsFalse(File.Exists(settingsPath), "The corrupt file must be moved away so the next save does not overwrite the original NAS path evidence.");
    }

    [TestMethod]
    public void CorruptSettingsNotice_ClearsAfterSuccessfulPreferenceSave()
    {
        using var temp = new TempDirectory();
        var settingsPath = Path.Combine(temp.Path, "settings.json");
        File.WriteAllText(settingsPath, "{ \"DestinationPath\": \"/photos/nas\", truncated");
        var store = new AppPreferencesStore(settingsPath);
        using var viewModel = CreateViewModel(store);
        Assert.IsTrue(viewModel.WorkflowDetail.Contains("設定ファイルが壊れていた", StringComparison.Ordinal));

        var destination = Path.Combine(temp.Path, "library");
        viewModel.DestinationPath = destination;
        Assert.IsTrue(File.Exists(settingsPath), "Editing a preference must save a fresh settings file.");

        Assert.IsFalse(viewModel.WorkflowDetail.Contains("設定ファイルが壊れていた", StringComparison.Ordinal),
            "Once the user re-saves preferences the notice has served its purpose.");
    }

    [TestMethod]
    public void ValidSettingsFile_ProducesNoCorruptionNotice()
    {
        using var temp = new TempDirectory();
        var settingsPath = Path.Combine(temp.Path, "settings.json");
        var store = new AppPreferencesStore(settingsPath);
        var preferences = new AppPreferences("/photos/nas", [".arw"], CameraAutoImport: true, CameraEventName: "x");
        Assert.IsTrue(store.Save(preferences, out var error), error);

        using var viewModel = CreateViewModel(store);

        Assert.AreEqual("/photos/nas", viewModel.DestinationPath);
        Assert.IsFalse(viewModel.LogText.Contains("壊れていた", StringComparison.Ordinal));
        Assert.IsFalse(viewModel.WorkflowDetail.Contains("壊れていた", StringComparison.Ordinal));
    }

    private static MainWindowViewModel CreateViewModel(IAppPreferencesStore store)
    {
        var provider = new EmptyVolumeProvider();
        return new MainWindowViewModel(
            provider,
            new StorageSessionTracker(provider),
            new CameraCardRootResolver(provider),
            store);
    }

    private sealed class EmptyVolumeProvider : IStorageVolumeProvider
    {
        public StringComparison PathComparison => StringComparison.Ordinal;
        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() => [];
        public MountedVolumeInfo? ResolveVolumeForPath(string path) => null;
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"PhotoOrganizerCorruptPrefs-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
