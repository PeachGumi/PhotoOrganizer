using System.Security.Cryptography;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class SafeCopyHashStoreTests
{
    private static string Sha256Of(string path)
    {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
    }

    [TestMethod]
    public async Task SuccessfulCopy_StoresVerifiedFinalHash()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "camera-data-for-store");
        var store = new DestinationHashStore();

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status);
        Assert.IsNotNull(result.DestinationPath);
        var info = new FileInfo(result.DestinationPath);
        Assert.IsTrue(
            store.TryGet(result.DestinationPath, info.Length, info.LastWriteTimeUtc, out var stored),
            "a verified final copy must be remembered in the destination hash store");
        Assert.AreEqual(Sha256Of(result.DestinationPath), stored);
    }

    [TestMethod]
    public async Task CopyWithoutStore_StillCopiesNormally()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "storeless-copy");

        var result = await new SafeCopyService().CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status);
        Assert.AreEqual("storeless-copy", File.ReadAllText(result.DestinationPath!));
    }

    [TestMethod]
    public async Task FailedCopy_StoresNothing()
    {
        using var temp = new TempDirectory();
        var source = Path.Combine(temp.Path, "empty.jpg");
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        File.WriteAllBytes(source, []);
        var store = new DestinationHashStore();

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Failed, result.Status);
        Assert.AreEqual(0, store.Count);
    }

    [TestMethod]
    public async Task StoredMismatchHash_SkipsReadingTheCollisionCandidate()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        var existing = Path.Combine(destinationDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "new-camera-bytes");
        File.WriteAllText(existing, "xxxxxxxxxxxxxxxx");
        var store = new DestinationHashStore();
        var info = new FileInfo(existing);
        // The stored hash is intentionally inaccurate (all zeros). A collision
        // candidate can never become a backup without a fresh read, so an
        // inaccurate exclusion costs at most a redundant copy. What matters here
        // is that the read itself is skipped when the store rules the candidate out.
        store.Put(existing, info.Length, info.LastWriteTimeUtc, new string('0', 64));

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status);
        Assert.AreEqual(Path.Combine(destinationDirectory, "DSC_0001_2.jpg"), result.DestinationPath,
            "a candidate ruled out by the store must not be re-read; the copy takes the suffix path");
        Assert.AreEqual("new-camera-bytes", File.ReadAllText(Path.Combine(destinationDirectory, "DSC_0001_2.jpg")));

        // Skipping the read also means no self-repair happens: a real read would
        // have replaced the inaccurate entry with the file's measured hash.
        var after = new FileInfo(existing);
        Assert.IsTrue(store.TryGet(existing, after.Length, after.LastWriteTimeUtc, out var remaining));
        Assert.AreEqual(new string('0', 64), remaining,
            "a ruled-out candidate must stay un-read, so its inaccurate entry is never corrected");
    }

    [TestMethod]
    public async Task StoredMatchingHash_StillReadsCandidate_BeforeSkippingAsDuplicate()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        var existing = Path.Combine(destinationDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "shared-bytes");
        File.WriteAllText(existing, "shared-bytes");
        var store = new DestinationHashStore();
        var info = new FileInfo(existing);
        store.Put(existing, info.Length, info.LastWriteTimeUtc, Sha256Of(source));

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.SkippedDuplicate, result.Status);
        Assert.AreEqual(existing, result.DestinationPath);
    }

    [TestMethod]
    public async Task StoredEqualButActuallyDifferentHash_IsDisprovedByFreshRead_AndStoreIsCorrected()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        var existing = Path.Combine(destinationDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "new-camera-bytes");
        File.WriteAllText(existing, "xxxxxxxxxxxxxxxx");
        var store = new DestinationHashStore();
        var info = new FileInfo(existing);
        // Stale entry claims the candidate equals the source. The fresh read must
        // disprove it; the copy must never treat the candidate as a duplicate.
        store.Put(existing, info.Length, info.LastWriteTimeUtc, Sha256Of(source));

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status,
            "a stored equal hash must never prove duplication without a fresh read");
        Assert.AreEqual(Path.Combine(destinationDirectory, "DSC_0001_2.jpg"), result.DestinationPath);

        // R6 self-repair: after the fresh read the stale entry must carry the
        // candidate's real hash, so the same file is never read again unchanged.
        var after = new FileInfo(existing);
        Assert.IsTrue(
            store.TryGet(existing, after.Length, after.LastWriteTimeUtc, out var corrected),
            "the fresh read must update the store entry for the collision candidate");
        Assert.AreEqual(Sha256Of(existing), corrected);
    }

    [TestMethod]
    public async Task UnknownCollisionCandidate_IsRememberedAfterItsFreshRead()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "DSC_0001.jpg");
        var existing = Path.Combine(destinationDirectory, "DSC_0001.jpg");
        File.WriteAllText(source, "new-camera-bytes");
        File.WriteAllText(existing, "xxxxxxxxxxxxxxxx");
        var store = new DestinationHashStore();

        var result = await new SafeCopyService(hashStore: store).CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status);
        var info = new FileInfo(existing);
        Assert.IsTrue(
            store.TryGet(existing, info.Length, info.LastWriteTimeUtc, out var stored),
            "a collision candidate read during resolution should be remembered like any other stable hash");
        Assert.AreEqual(Sha256Of(existing), stored);
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"PhotoOrganizerCacheFill-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try
            {
                Directory.Delete(Path, recursive: true);
            }
            catch
            {
                // Test cleanup only. Never used for application/user data.
            }
        }
    }
}
