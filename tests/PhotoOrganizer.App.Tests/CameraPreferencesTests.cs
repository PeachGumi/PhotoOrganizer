using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

/// <summary>
/// The camera auto-import settings (CameraAutoImport / CameraEventName) were removed
/// together with the feature. These tests pin the migration contract: settings files
/// written by versions that still had those keys must keep loading without being
/// quarantined as corrupt.
/// </summary>
[TestClass]
public sealed class CameraPreferencesTests : IDisposable
{
    private readonly string _directory;

    public CameraPreferencesTests()
    {
        _directory = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraPrefs-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        try { if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true); } catch { }
    }

    private string SettingsPath => Path.Combine(_directory, "settings.json");

    [TestMethod]
    public void LegacySettingsWithRemovedCameraKeys_LoadsWithoutCorruption()
    {
        // A settings file written when the camera auto-import feature still existed.
        File.WriteAllText(SettingsPath, """
        {
          "DestinationPath": "/photos/library",
          "RawExtensions": [".arw"],
          "CameraAutoImport": true,
          "CameraEventName": "GRスナップ"
        }
        """);

        var store = new AppPreferencesStore(SettingsPath);
        var loaded = store.Load(out var corruptionWarning);

        Assert.IsNull(corruptionWarning,
            "Removed keys must be ignored, not treated as corruption (no .corrupt quarantine).");
        Assert.AreEqual("/photos/library", loaded.DestinationPath);
        CollectionAssert.AreEqual(new[] { ".arw" }, loaded.RawExtensions);
        Assert.IsTrue(File.Exists(SettingsPath), "The original file must stay in place.");
        Assert.AreEqual(0, Directory.GetFiles(_directory, "settings.json.corrupt-*").Length);
    }

    [TestMethod]
    public void LegacySettingsWithoutCameraFields_Loads()
    {
        File.WriteAllText(SettingsPath, """
        {
          "DestinationPath": "/photos/library",
          "RawExtensions": [".arw"]
        }
        """);

        var store = new AppPreferencesStore(SettingsPath);
        var loaded = store.Load(out var corruptionWarning);

        Assert.IsNull(corruptionWarning);
        Assert.AreEqual("/photos/library", loaded.DestinationPath);
    }

    [TestMethod]
    public void MissingSettingsFile_LoadsDefaults()
    {
        var store = new AppPreferencesStore(SettingsPath);
        var loaded = store.Load(out var corruptionWarning);
        Assert.IsNull(corruptionWarning);
        Assert.AreEqual(AppPreferences.Default.DestinationPath, loaded.DestinationPath);
    }

    [TestMethod]
    public void Preferences_RoundTrip()
    {
        var store = new AppPreferencesStore(SettingsPath);
        var preferences = new AppPreferences("/photos/library", [".arw", ".dng"]);
        Assert.IsTrue(store.Save(preferences, out var error), error);

        var loaded = store.Load(out var corruptionWarning);
        Assert.IsNull(corruptionWarning);
        Assert.AreEqual("/photos/library", loaded.DestinationPath);
        CollectionAssert.AreEqual(new[] { ".arw", ".dng" }, loaded.RawExtensions);
    }
}
