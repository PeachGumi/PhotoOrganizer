using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class CameraImportLedgerStoreTests : IDisposable
{
    private readonly string _directory;

    public CameraImportLedgerStoreTests()
    {
        _directory = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraLedger-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        try { if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true); } catch { }
    }

    private string LedgerPath => Path.Combine(_directory, "camera-import-ledger.json");

    [TestMethod]
    public void MissingFile_LoadsEmpty()
    {
        var store = new CameraImportLedgerStore(LedgerPath);
        Assert.AreEqual(0, store.Load().Count);
    }

    [TestMethod]
    public void SaveThenLoad_RoundTripsKeys()
    {
        var store = new CameraImportLedgerStore(LedgerPath);
        var keys = new[] { "sn:1|dcim/a.jpg|100", "name:cam|dcim/b.jpg|200" };
        Assert.IsTrue(store.Save(keys, out var error), error);

        var reloaded = new CameraImportLedgerStore(LedgerPath).Load();
        CollectionAssert.AreEquivalent(keys, reloaded.ToArray());
    }

    [TestMethod]
    public void SaveEmpty_OverwritesPreviousContent()
    {
        var store = new CameraImportLedgerStore(LedgerPath);
        Assert.IsTrue(store.Save(["a"], out _));
        Assert.IsTrue(store.Save([], out _));
        Assert.AreEqual(0, store.Load().Count);
    }

    [TestMethod]
    public void CorruptFile_LoadsEmpty()
    {
        File.WriteAllText(LedgerPath, "{ not json");
        Assert.AreEqual(0, new CameraImportLedgerStore(LedgerPath).Load().Count);
    }

    [TestMethod]
    public void DuplicateKeys_AreDeduplicated()
    {
        var store = new CameraImportLedgerStore(LedgerPath);
        Assert.IsTrue(store.Save(["a", "a", "b"], out _));
        CollectionAssert.AreEquivalent(new[] { "a", "b" }, store.Load().ToArray());
    }
}
