using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class JsonSettingsFileTests
{
    [TestMethod]
    public void Load_MissingFileReturnsFallback()
    {
        using var temp = new TempDirectory();
        var fallback = new TestSettings("fallback", 1);

        var loaded = JsonSettingsFile.Load(Path.Combine(temp.Path, "missing.json"), fallback);

        Assert.AreEqual(fallback, loaded);
    }

    [TestMethod]
    public void SaveAndLoad_RoundTripsSettings()
    {
        using var temp = new TempDirectory();
        var path = Path.Combine(temp.Path, "nested", "settings.json");
        var expected = new TestSettings("value", 42);

        var saved = JsonSettingsFile.Save(path, expected, out var error);
        var loaded = JsonSettingsFile.Load(path, new TestSettings("fallback", 0));

        Assert.IsTrue(saved, error);
        Assert.AreEqual(expected, loaded);
        Assert.IsFalse(Directory.EnumerateFiles(Path.GetDirectoryName(path)!, "*.tmp-*", SearchOption.TopDirectoryOnly).Any());
    }


    [TestMethod]
    public void Load_CorruptFile_QuarantinesCorruptFileAndReturnsFallback()
    {
        using var temp = new TempDirectory();
        var path = Path.Combine(temp.Path, "settings.json");
        const string corruptJson = "{ \"DestinationPath\": \"/photos/nas\", truncated";
        File.WriteAllText(path, corruptJson);
        var fallback = new TestSettings("fallback", 1);

        var loaded = JsonSettingsFile.Load(path, fallback, out var corruption);

        Assert.AreEqual(fallback, loaded);
        Assert.IsNotNull(corruption, "A corrupt settings file must be reported instead of silently falling back.");
        Assert.IsFalse(File.Exists(path), "The corrupt file must be moved away so a later save does not overwrite the original.");
        Assert.IsNotNull(corruption.BackupPath, "The original contents must be quarantined instead of destroyed.");
        StringAssert.Contains(Path.GetFileName(corruption.BackupPath), "settings.json.corrupt-");
        Assert.AreEqual(corruptJson, File.ReadAllText(corruption.BackupPath));
    }

    [TestMethod]
    public void Load_MissingFile_ReportsNoCorruption()
    {
        using var temp = new TempDirectory();
        var fallback = new TestSettings("fallback", 1);

        var loaded = JsonSettingsFile.Load(Path.Combine(temp.Path, "missing.json"), fallback, out var corruption);

        Assert.AreEqual(fallback, loaded);
        Assert.IsNull(corruption);
    }

    [TestMethod]
    public void Load_ValidFile_ReportsNoCorruption()
    {
        using var temp = new TempDirectory();
        var path = Path.Combine(temp.Path, "settings.json");
        var expected = new TestSettings("value", 42);
        Assert.IsTrue(JsonSettingsFile.Save(path, expected, out var error), error);

        var loaded = JsonSettingsFile.Load(path, new TestSettings("fallback", 0), out var corruption);

        Assert.AreEqual(expected, loaded);
        Assert.IsNull(corruption);
    }

    private sealed record TestSettings(string Name, int Count);

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"PhotoOrganizerSettingsTests-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
