using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class SafeCopyRaceSafetyTests
{
    [TestMethod]
    public async Task ConcurrentRealFinalization_SameNameDoesNotOverwriteCommittedFile()
    {
        if (!OperatingSystem.IsMacOS()) return;

        for (var attempt = 0; attempt < 64; attempt++)
        {
            using var temp = new TempDirectory();
            var firstTemporaryPath = Path.Combine(temp.Path, ".partial-first");
            var secondTemporaryPath = Path.Combine(temp.Path, ".partial-second");
            var finalPath = Path.Combine(temp.Path, "photo.jpg");
            File.WriteAllText(firstTemporaryPath, "first-finalization-payload");
            File.WriteAllText(secondTemporaryPath, "second-finalization-payload-with-different-size");

            using var start = new Barrier(2);
            var durability = new PlatformFileDurabilityService();
            var results = await Task.WhenAll(
                Task.Run(() => FinalizeAtBarrier(durability, start, firstTemporaryPath, finalPath)),
                Task.Run(() => FinalizeAtBarrier(durability, start, secondTemporaryPath, finalPath)));

            Assert.AreEqual(
                1,
                results.Count(result => result.Status == FinalizeFileStatus.Committed),
                $"attempt {attempt}: {string.Join(" | ", results.Select(result => result.Error ?? result.Status.ToString()))}");
            Assert.AreEqual(
                1,
                results.Count(result => result.Status == FinalizeFileStatus.DestinationExists),
                $"attempt {attempt}: {string.Join(" | ", results.Select(result => result.Error ?? result.Status.ToString()))}");
            var finalPayload = File.ReadAllText(finalPath);
            Assert.IsTrue(
                finalPayload is "first-finalization-payload" or "second-finalization-payload-with-different-size",
                $"attempt {attempt}: unexpected final payload {finalPayload}");
        }
    }

    private static FinalizeFileResult FinalizeAtBarrier(
        PlatformFileDurabilityService durability,
        Barrier start,
        string temporaryPath,
        string finalPath)
    {
        start.SignalAndWait();
        return durability.FinalizeNewFile(temporaryPath, finalPath, DateTime.UtcNow);
    }

    [TestMethod]
    public async Task FinalNameClaimedDuringFinalize_PreservesCompetitorAndUsesSuffix()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        File.WriteAllText(source, "irreplaceable-camera-data");

        var result = await new SafeCopyService(new ClaimFirstFinalNameDurabilityService())
            .CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Copied, result.Status, result.Error);
        Assert.AreEqual("irreplaceable-camera-data", File.ReadAllText(source));
        Assert.AreEqual("competing-user-data", File.ReadAllText(Path.Combine(destinationDirectory, "photo.jpg")));
        Assert.AreEqual("irreplaceable-camera-data", File.ReadAllText(Path.Combine(destinationDirectory, "photo_2.jpg")));
        Assert.IsFalse(Directory.EnumerateFiles(destinationDirectory, ".partial-*", SearchOption.TopDirectoryOnly).Any());
    }

    [TestMethod]
    public async Task ConcurrentCopyOfNewName_WaitsForPublicationBeforeDuplicateProof()
    {
        using var temp = new TempDirectory();
        using var gate = new DestinationPathGate();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var firstSource = Path.Combine(Directory.CreateDirectory(Path.Combine(temp.Path, "first")).FullName, "photo.jpg");
        var secondSource = Path.Combine(Directory.CreateDirectory(Path.Combine(temp.Path, "second")).FullName, "photo.jpg");
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var finalPath = Path.Combine(destination, "photo.jpg");
        const string payload = "synthetic-photo-payload";
        File.WriteAllText(firstSource, payload);
        File.WriteAllText(secondSource, payload);

        var durability = new PausedPublicationDurabilityService(gate, timeout.Token);
        var service = new SafeCopyService(durability);
        var first = Task.Run(() => service.CopyAsync(firstSource, destination, gate, timeout.Token));
        Task<CopyResult>? second = null;
        try
        {
            var publicationProtected = await durability.Published.Task.WaitAsync(timeout.Token);
            second = service.CopyAsync(secondSource, destination, gate, timeout.Token);
            // On an unprotected build let the contender finish while the publisher is
            // paused, so the sharing violation does not depend on thread scheduling.
            if (!publicationProtected)
            {
                await second.WaitAsync(timeout.Token);
            }
        }
        finally
        {
            durability.FinishPublication.TrySetResult();
            await Task.WhenAll(first, second ?? first);
        }

        var firstResult = await first;
        var secondResult = await second;
        Assert.AreEqual(CopyStatus.Copied, firstResult.Status, firstResult.Error);
        Assert.AreEqual(CopyStatus.SkippedDuplicate, secondResult.Status, secondResult.Error);
        Assert.AreEqual(finalPath, firstResult.DestinationPath);
        Assert.AreEqual(finalPath, secondResult.DestinationPath);
        Assert.AreEqual(payload, File.ReadAllText(finalPath));
        Assert.AreEqual(payload, File.ReadAllText(firstSource));
        Assert.AreEqual(payload, File.ReadAllText(secondSource));
        CollectionAssert.AreEqual(new[] { finalPath }, Directory.GetFiles(destination));
    }

    private sealed class PausedPublicationDurabilityService(DestinationPathGate gate, CancellationToken cancellationToken)
        : IFileDurabilityService
    {
        public TaskCompletionSource<bool> Published { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource FinishPublication { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc)
        {
            File.Move(temporaryPath, finalPath, overwrite: false);
            File.SetLastWriteTimeUtc(finalPath, lastWriteUtc);
            Published.SetResult(gate.ForPath(finalPath).CurrentCount == 0);
            FinishPublication.Task.Wait(cancellationToken);
            return new(FinalizeFileStatus.Committed, true);
        }

        public DurabilityResult EnsureDurable(string filePath) => FinishPublication.Task.IsCompleted
            ? new(true)
            : throw new IOException("Duplicate durability overlapped new-file publication.");
    }

    [TestMethod]
    public async Task FinalizationFailureBeforeMove_CleansOnlyOwnedPartialAndPreservesSource()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        File.WriteAllText(source, "irreplaceable-camera-data");

        var result = await new SafeCopyService(new FailBeforeMoveDurabilityService())
            .CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Failed, result.Status);
        Assert.AreEqual("irreplaceable-camera-data", File.ReadAllText(source));
        Assert.IsFalse(File.Exists(Path.Combine(destinationDirectory, "photo.jpg")));
        Assert.IsFalse(Directory.EnumerateFiles(destinationDirectory, ".partial-*", SearchOption.TopDirectoryOnly).Any());
    }

    [TestMethod]
    public async Task ExistingByteIdenticalFileWithoutDurabilityProof_IsNotAcceptedAsDuplicate()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        var destination = Path.Combine(destinationDirectory, "photo.jpg");
        File.WriteAllText(source, "same-bytes");
        File.WriteAllText(destination, "same-bytes");

        var result = await new SafeCopyService(new DuplicateDurabilityFailureService())
            .CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Failed, result.Status);
        Assert.AreEqual(destination, result.DestinationPath);
        Assert.AreEqual("same-bytes", File.ReadAllText(source));
        Assert.AreEqual("same-bytes", File.ReadAllText(destination));
        StringAssert.Contains(result.Error ?? string.Empty, "simulated duplicate durability failure");
    }

    [TestMethod]
    public async Task ExistingDuplicateChangedDuringDurability_IsRejectedAfterFreshHash()
    {
        using var temp = new TempDirectory();
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        var destination = Path.Combine(destinationDirectory, "photo.jpg");
        File.WriteAllText(source, "camera-data");
        File.WriteAllText(destination, "camera-data");

        var result = await new SafeCopyService(new MutatingDuplicateDurabilityService())
            .CopyAsync(source, destinationDirectory);

        Assert.AreEqual(CopyStatus.Failed, result.Status);
        Assert.AreEqual("camera-data", File.ReadAllText(source));
        Assert.AreEqual("edited-data", File.ReadAllText(destination));
        Assert.IsFalse(Directory.EnumerateFiles(destinationDirectory, ".partial-*").Any());
    }

    private sealed class MutatingDuplicateDurabilityService : IFileDurabilityService
    {
        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            throw new NotSupportedException();

        public DurabilityResult EnsureDurable(string filePath)
        {
            File.WriteAllText(filePath, "edited-data");
            return new(true);
        }
    }

    private sealed class ClaimFirstFinalNameDurabilityService : IFileDurabilityService
    {
        private int _calls;

        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc)
        {
            if (Interlocked.Increment(ref _calls) == 1)
            {
                File.WriteAllText(finalPath, "competing-user-data");
                return new FinalizeFileResult(FinalizeFileStatus.DestinationExists, false);
            }

            File.Move(temporaryPath, finalPath, overwrite: false);
            File.SetLastWriteTimeUtc(finalPath, lastWriteUtc);
            return new FinalizeFileResult(FinalizeFileStatus.Committed, true);
        }

        public DurabilityResult EnsureDurable(string filePath) => new(true);
    }

    private sealed class FailBeforeMoveDurabilityService : IFileDurabilityService
    {
        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            new(FinalizeFileStatus.Failed, false, "simulated failure before move");

        public DurabilityResult EnsureDurable(string filePath) => new(true);
    }

    private sealed class DuplicateDurabilityFailureService : IFileDurabilityService
    {
        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            throw new NotSupportedException();

        public DurabilityResult EnsureDurable(string filePath) =>
            new(false, "simulated duplicate durability failure");
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"PhotoOrganizerSafeCopyRace-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
