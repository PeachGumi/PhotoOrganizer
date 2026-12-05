using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;
using PhotoOrganizer.Core;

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
    public void CreateBatchRoot_ReturnsFreshUniqueDirectoriesThatNeverReuseResidue()
    {
        var deviceRoot = DeviceRoot();
        var runRoot = Path.Combine(deviceRoot, "run-stale");
        Directory.CreateDirectory(runRoot);
        File.WriteAllBytes(Path.Combine(runRoot, "leftover.JPG"), [1, 2, 3]);

        var first = _store.CreateBatchRoot(deviceRoot);
        var second = _store.CreateBatchRoot(deviceRoot);

        Assert.AreNotEqual(first, second, "Every batch must receive its own root.");
        Assert.IsTrue(Directory.Exists(first));
        Assert.IsTrue(Directory.Exists(second));
        Assert.IsTrue(PathSafety.IsSameOrDescendant(first, _root, StringComparison.Ordinal));
        Assert.AreEqual(0, Directory.EnumerateFiles(first, "*", SearchOption.AllDirectories).Count());
    }

    [TestMethod]
    public void CreateBatchRoot_NeverContainsPreExistingFiles()
    {
        var deviceRoot = DeviceRoot();
        var root = _store.CreateBatchRoot(deviceRoot);
        File.WriteAllBytes(Path.Combine(root, "orphan.JPG"), [9]);

        var next = _store.CreateBatchRoot(deviceRoot);
        Assert.AreEqual(0, Directory.EnumerateFiles(next, "*", SearchOption.AllDirectories).Count(),
            "A new batch root must be empty: interrupted residue is never scanned or reused.");
    }

    [TestMethod]
    public void TryFinalizePartial_MovesWithoutOverwrite()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var staging = Path.Combine(deviceRoot, "DCIM", "100CAM", "R0001.JPG");

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3));
        Assert.IsFalse(File.Exists(partial));
        CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, File.ReadAllBytes(staging));
    }

    [TestMethod]
    public void TryFinalizePartial_SizeMismatchCollision_FailsWithoutTouchingEitherFile()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var staging = Path.Combine(deviceRoot, "R0001.JPG");
        File.WriteAllBytes(staging, [9, 9]);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);

        Assert.IsFalse(_store.TryFinalizePartial(partial, staging, 3),
            "An occupied final name must fail instead of being deleted or overwritten.");
        CollectionAssert.AreEqual(new byte[] { 9, 9 }, File.ReadAllBytes(staging),
            "The pre-existing file must survive byte-identical.");
        Assert.IsTrue(File.Exists(partial), "The partial must not be consumed on failure.");
    }

    [TestMethod]
    public void TryFinalizePartial_SameSizeCollision_FailsAndLeavesBothFilesUntouched()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var staging = Path.Combine(deviceRoot, "R0001.JPG");
        File.WriteAllBytes(staging, [7, 7, 7]);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);

        // Same size proves nothing without a source hash: the existing file must not be
        // passed off as the fresh download, deleted, or overwritten.
        Assert.IsFalse(_store.TryFinalizePartial(partial, staging, 3));
        CollectionAssert.AreEqual(new byte[] { 7, 7, 7 }, File.ReadAllBytes(staging));
        CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, File.ReadAllBytes(partial));
    }

    [TestMethod]
    public void TryFinalizePartial_RefusesOutsideRoot()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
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
        Directory.CreateDirectory(deviceRoot);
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
        Directory.CreateDirectory(deviceRoot);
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
        Directory.CreateDirectory(deviceRoot);
        Assert.IsFalse(_store.TryDeleteStagedFile(deviceRoot));
        Assert.IsTrue(Directory.Exists(deviceRoot));
    }

    [TestMethod]
    public void TryDeleteStagedFile_MissingFile_ReturnsFalse() =>
        Assert.IsFalse(_store.TryDeleteStagedFile(Path.Combine(DeviceRoot(), "missing.jpg")));

    private string PopulateBatch(string batchName, params string[] files)
    {
        var batch = Path.Combine(DeviceRoot(), batchName);
        foreach (var file in files)
        {
            var path = Path.Combine(batch, file);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, [1, 2, 3]);
        }
        if (files.Length == 0) Directory.CreateDirectory(batch);
        return batch;
    }

    [TestMethod]
    public void CleanupAbandonedBatches_DeletesOnlyBatchDirectoriesRecursively()
    {
        var staleA = PopulateBatch("batch-stale-a", "DCIM/100CAM/R0001.JPG", "DCIM/100CAM/R0002.MOV");
        var staleB = PopulateBatch("batch-stale-b", "DCIM/R0003.JPG");
        var runDir = Path.Combine(DeviceRoot(), "run-other");
        Directory.CreateDirectory(runDir);
        var runFile = Path.Combine(runDir, "keep.JPG");
        File.WriteAllBytes(runFile, [9]);
        var strayFile = Path.Combine(DeviceRoot(), ".camera-partial-orphan");
        File.WriteAllBytes(strayFile, [9]);

        var result = _store.CleanupAbandonedBatches(DeviceRoot());

        Assert.AreEqual(2, result.DeletedBatches, "Both stale batch roots must be removed.");
        Assert.AreEqual(0, result.Failures);
        Assert.IsFalse(Directory.Exists(staleA));
        Assert.IsFalse(Directory.Exists(staleB));
        Assert.IsTrue(File.Exists(runFile), "Non-batch directories must never be touched.");
        Assert.IsTrue(File.Exists(strayFile), "Files directly under the device root are not batch residue.");
    }

    [TestMethod]
    public void CleanupAbandonedBatches_ContainingSymlink_RefusesBatchAndLeavesTargetUntouched()
    {
        if (OperatingSystem.IsWindows()) Assert.Inconclusive("Symlink creation needs privileges on Windows.");

        var victimDirectory = Path.Combine(Path.GetTempPath(), $"victimdir-{Guid.NewGuid():N}");
        Directory.CreateDirectory(victimDirectory);
        var victim = Path.Combine(victimDirectory, "keep.jpg");
        File.WriteAllBytes(victim, [1]);
        var batch = PopulateBatch("batch-stale-a", "DCIM/R0001.JPG");
        var link = Path.Combine(batch, "evil-link");
        try
        {
            Directory.CreateSymbolicLink(link, victimDirectory);

            var result = _store.CleanupAbandonedBatches(DeviceRoot());

            Assert.AreEqual(0, result.DeletedBatches, "A batch containing a symlink must be refused wholesale.");
            Assert.IsTrue(result.Failures >= 1);
            Assert.IsTrue(Directory.Exists(batch), "The refused batch root must remain in place.");
            Assert.IsTrue(File.Exists(victim), "Symlink targets outside the staging root must never be deleted.");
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
    public void CleanupAbandonedBatches_DirectorySymlinkAsBatchEntry_IsNotFollowed()
    {
        if (OperatingSystem.IsWindows()) Assert.Inconclusive("Symlink creation needs privileges on Windows.");

        var victimDirectory = Path.Combine(Path.GetTempPath(), $"victimdir-{Guid.NewGuid():N}");
        Directory.CreateDirectory(victimDirectory);
        var victim = Path.Combine(victimDirectory, "keep.jpg");
        File.WriteAllBytes(victim, [1]);
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var linkAsBatch = Path.Combine(deviceRoot, "batch-looks-real");
        try
        {
            Directory.CreateSymbolicLink(linkAsBatch, victimDirectory);

            var result = _store.CleanupAbandonedBatches(DeviceRoot());

            Assert.AreEqual(0, result.DeletedBatches, "A batch-named symlink must never be traversed or deleted.");
            Assert.IsTrue(File.Exists(victim));
        }
        catch (IOException)
        {
            Assert.Inconclusive("Symlink creation is not permitted in this environment.");
        }
        finally
        {
            try { if (Directory.Exists(linkAsBatch)) Directory.Delete(linkAsBatch); } catch { }
            try { Directory.Delete(victimDirectory, recursive: true); } catch { }
        }
    }

    [TestMethod]
    public void CleanupAbandonedBatches_MissingDeviceRoot_SucceedsWithNothingDeleted()
    {
        var result = _store.CleanupAbandonedBatches(DeviceRoot());
        Assert.AreEqual(0, result.DeletedBatches);
        Assert.AreEqual(0, result.Failures);
    }

    [TestMethod]
    public void CleanupAbandonedBatches_RefusesPathOutsideStagingRoot()
    {
        var result = _store.CleanupAbandonedBatches(Path.GetTempPath());
        Assert.AreEqual(0, result.DeletedBatches);
        Assert.IsTrue(result.Failures >= 1, "Foreign paths must be refused, not cleaned.");
    }

    [TestMethod]
    public void TryFinalizePartial_RestoresModifiedTimestampAfterMove()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var staging = Path.Combine(deviceRoot, "DCIM", "R0001.MOV");
        var modified = new DateTimeOffset(2026, 12, 1, 10, 1, 0, TimeSpan.Zero);

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3, modified, null));
        var written = File.GetLastWriteTimeUtc(staging);
        Assert.AreEqual(modified.UtcDateTime, written,
            "The camera-reported modification time must replace the transfer time so date resolution sees the capture day.");
    }

    [TestMethod]
    public void TryFinalizePartial_FallsBackToCreatedWhenModifiedIsNull()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var staging = Path.Combine(deviceRoot, "DCIM", "R0001.MOV");
        var created = new DateTimeOffset(2026, 11, 30, 23, 30, 0, TimeSpan.Zero);

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3, null, created));
        Assert.AreEqual(created.UtcDateTime, File.GetLastWriteTimeUtc(staging));
    }

    [TestMethod]
    public void TryFinalizePartial_BothTimestampsNull_LeavesTransferTimeUntouched()
    {
        var deviceRoot = DeviceRoot();
        Directory.CreateDirectory(deviceRoot);
        var partial = _store.CreatePartialPath(deviceRoot);
        File.WriteAllBytes(partial, [1, 2, 3]);
        var staging = Path.Combine(deviceRoot, "DCIM", "R0001.MOV");
        var before = DateTime.UtcNow;

        Assert.IsTrue(_store.TryFinalizePartial(partial, staging, 3, null, null));
        var written = File.GetLastWriteTimeUtc(staging);
        Assert.IsTrue(written >= before.AddMinutes(-1),
            "With no camera timestamps the transfer time must be kept as-is.");
    }

}
