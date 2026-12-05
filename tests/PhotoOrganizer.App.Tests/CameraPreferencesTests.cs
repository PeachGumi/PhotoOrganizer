using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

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
    public void LegacySettingsWithoutCameraFields_LoadsDefaults()
    {
        // A settings file written before camera support has no camera fields at all.
        File.WriteAllText(SettingsPath, """
        {
          "DestinationPath": "/photos/library",
          "RawExtensions": [".arw"]
        }
        """);

        var store = new AppPreferencesStore(SettingsPath);
        var loaded = store.Load(out _);

        Assert.AreEqual("/photos/library", loaded.DestinationPath);
        Assert.IsTrue(loaded.EffectiveCameraAutoImport, "Auto camera import must default to true.");
        Assert.AreEqual("カメラ取り込み", loaded.EffectiveCameraEventName);
    }

    [TestMethod]
    public void MissingSettingsFile_LoadsDefaults()
    {
        var store = new AppPreferencesStore(SettingsPath);
        var loaded = store.Load(out _);
        Assert.IsTrue(loaded.EffectiveCameraAutoImport);
        Assert.AreEqual("カメラ取り込み", loaded.EffectiveCameraEventName);
    }

    [TestMethod]
    public void CameraSettings_RoundTrip()
    {
        var store = new AppPreferencesStore(SettingsPath);
        var preferences = new AppPreferences(
            "/photos/library",
            [".arw"],
            CameraAutoImport: false,
            CameraEventName: "GRスナップ");
        Assert.IsTrue(store.Save(preferences, out var error), error);

        var loaded = store.Load(out _);
        Assert.IsFalse(loaded.EffectiveCameraAutoImport);
        Assert.AreEqual("GRスナップ", loaded.EffectiveCameraEventName);
    }

    [TestMethod]
    public void BlankCameraEventName_FallsBackToDefault()
    {
        var preferences = new AppPreferences("/x", [".arw"], CameraAutoImport: true, CameraEventName: "  ");
        Assert.AreEqual("カメラ取り込み", preferences.EffectiveCameraEventName);
    }

    [TestMethod]
    public void NullCameraEventName_FallsBackToDefault()
    {
        var preferences = new AppPreferences("/x", [".arw"]);
        Assert.AreEqual("カメラ取り込み", preferences.EffectiveCameraEventName);
        Assert.IsTrue(preferences.EffectiveCameraAutoImport);
    }
}
