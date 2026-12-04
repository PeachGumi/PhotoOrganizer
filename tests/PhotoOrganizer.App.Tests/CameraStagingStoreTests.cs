using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class CameraStagingStoreTests : IDisposable
{
    private readonly string _root;
    private readonly CameraStagingStore _store;

    public CameraStagingStoreTests()
    {
        _root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraStaging-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_root);
        _store = new CameraStagingStore(_root);
    }

    public void Dispose()
    {
        try { if (Directory.Exists(_root)) Directory.Delete(_root, recursive: true); } catch { }
    }

    private string DeviceRoot() => _store.GetDeviceRoot("sn:abc");

    [TestMethod]
    public void DeviceDirectoryName_IsSafeAndDeterministic()
    {
        var name = _store.GetDeviceDirectoryName("sn:serial with spaces/and\\slashes..");
        StringAssert.StartsWith(name, "device-");
        Assert.IsFalse(name.Contains('/'));
        Assert.IsFalse(name.Contains('\\'));
        Assert.IsFalse(name.Contains(".."));
        Assert.AreEqual(name, _store.GetDeviceDirectoryName("sn:serial with spaces/and\\slashes.."));
        Assert.AreNotEqual(name, _store.GetDeviceDirectoryName("sn:other"));
    }

    [TestMethod]
    public void CleanupPartials_RemovesOnlyPartialFiles()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var partial = Path.Combine(deviceRoot, ".camera-partial-abc");
        var nested = Path.Combine(deviceRoot, "DCIM");
        Directory.CreateDirectory(nested);
        var nestedPartial = Path.Combine(nested, ".camera-partial-def");
        var final = Path.Combine(nested, "R0001.JPG");
        File.WriteAllBytes(partial, [1]);
        File.WriteAllBytes(nestedPartial, [2]);
        File.WriteAllBytes(final, [3]);

        Assert.AreEqual(2, _store.CleanupPartials(deviceRoot));
        Assert.IsFalse(File.Exists(partial));
        Assert.IsFalse(File.Exists(nestedPartial));
        Assert.IsTrue(File.Exists(final), "Final staged files must survive partial cleanup.");
    }

    [TestMethod]
    public void PrepareDeviceRoot_CreatesDirectoryAndCleansPartials()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        File.WriteAllBytes(Path.Combine(deviceRoot, ".camera-partial-x"), [1]);
        _store.PrepareDeviceRoot(deviceRoot);
        Assert.IsTrue(Directory.Exists(deviceRoot));
        Assert.AreEqual(0, Directory.EnumerateFiles(deviceRoot, ".camera-partial-*").Count());
    }

    [TestMethod]
    public void TryFinalizePartial_MovesWithoutOverwrite()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var staging = Path.Combine(deviceRoot, "DCIM", "100CAM", "R0001.JPG");

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3));
        Assert.IsFalse(File.Exists(partial));
        CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, File.ReadAllBytes(staging));
    }

    [TestMethod]
    public void TryFinalizePartial_ReplacesStaleSizeMismatch()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var staging = Path.Combine(deviceRoot, "R0001.JPG");
        File.WriteAllBytes(staging, [9, 9]);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3));
        CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, File.ReadAllBytes(staging));
    }

    [TestMethod]
    public void TryFinalizePartial_ReusesMatchingExistingFile()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var staging = Path.Combine(deviceRoot, "R0001.JPG");
        File.WriteAllBytes(staging, [7, 7, 7]);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);

        // Same size already staged: the new partial is redundant and gets dropped.
        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3));
        CollectionAssert.AreEqual(new byte[] { 7, 7, 7 }, File.ReadAllBytes(staging));
    }

    [TestMethod]
    public void TryFinalizePartial_RefusesOutsideRoot()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var outside = Path.Combine(Path.GetTempPath(), $"outside-{Guid.NewGuid():N}.jpg");

        Assert.IsFalse(_store.TryFinalizePartial(partial, outside, 3));
        Assert.IsFalse(File.Exists(outside));
    }

    [TestMethod]
    public void TryDeleteStagedFile_DeletesVerifiedFileInsideRoot()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var file = Path.Combine(deviceRoot, "DCIM", "R0001.JPG");
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        File.WriteAllBytes(file, [1, 2, 3]);

        Assert.IsTrue(_store.TryDeleteStagedFile(file));
        Assert.IsFalse(File.Exists(file));
        Assert.IsTrue(Directory.Exists(deviceRoot), "Directories must never be removed.");
    }

    [TestMethod]
    public void TryDeleteStagedFile_RefusesOutsideRoot()
    {
        var outside = Path.Combine(Path.GetTempPath(), $"victim-{Guid.NewGuid():N}.jpg");
        File.WriteAllBytes(outside, [1]);
        try
        {
            Assert.IsFalse(_store.TryDeleteStagedFile(outside));
            Assert.IsTrue(File.Exists(outside), "Files outside the staging root must never be deleted.");
        }
        finally
        {
            File.Delete(outside);
        }
    }

    [TestMethod]
    public void TryDeleteStagedFile_RefusesTraversalEscape()
    {
        var victim = Path.Combine(Path.GetTempPath(), $"victim-{Guid.NewGuid():N}.jpg");
        File.WriteAllBytes(victim, [1]);
        try
        {
            var traversal = Path.Combine(DeviceRoot(), "..", "..", "..", Path.GetFileName(victim));
            Assert.IsFalse(_store.TryDeleteStagedFile(traversal));
        }
        finally
        {
            File.Delete(victim);
        }
    }

    [TestMethod]
    public void TryDeleteStagedFile_RefusesSymlinkEscape()
    {
        if (OperatingSystem.IsWindows()) Assert.Inconclusive("Symlink creation needs privileges on Windows.");

        var victimDirectory = Path.Combine(Path.GetTempPath(), $"victimdir-{Guid.NewGuid():N}");
        Directory.CreateDirectory(victimDirectory);
        var victim = Path.Combine(victimDirectory, "keep.jpg");
        File.WriteAllBytes(victim, [1]);
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        var link = Path.Combine(deviceRoot, "link");
        try
        {
            Directory.CreateSymbolicLink(link, victimDirectory);
            Assert.IsFalse(_store.TryDeleteStagedFile(Path.Combine(link, "keep.jpg")));
            Assert.IsTrue(File.Exists(victim), "Symlinked targets outside the root must never be deleted.");
        }
        catch (IOException)
        {
            Assert.Inconclusive("Symlink creation is not permitted in this environment.");
        }
        finally
        {
            try { if (Directory.Exists(link)) Directory.Delete(link); } catch { }
            try { Directory.Delete(victimDirectory, recursive: true); } catch { }
        }
    }

    [TestMethod]
    public void TryDeleteStagedFile_RefusesDirectories()
    {
        var deviceRoot = DeviceRoot();
        _store.PrepareDeviceRoot(deviceRoot);
        Assert.IsFalse(_store.TryDeleteStagedFile(deviceRoot));
        Assert.IsTrue(Directory.Exists(deviceRoot));
    }

    [TestMethod]
    public void TryDeleteStagedFile_MissingFile_ReturnsFalse() =>
        Assert.IsFalse(_store.TryDeleteStagedFile(Path.Combine(DeviceRoot(), "missing.jpg")));
}
