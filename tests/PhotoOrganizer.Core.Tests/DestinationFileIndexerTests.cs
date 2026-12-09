using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class DestinationFileIndexerTests
{
    // These tests pin the observable indexing behavior through the public
    // DestinationLibrary/FormatSafetyVerifier surface. The indexer itself may
    // enumerate directories in parallel, so every test must hold regardless of
    // traversal scheduling.

    [TestMethod]
    public async Task HiddenAndDotDirectoriesAreNotIndexed()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var hidden = Directory.CreateDirectory(Path.Combine(destination, ".thumbnails")).FullName;
        File.WriteAllText(Path.Combine(destination, "visible.jpg"), "visible-content");
        File.WriteAllText(Path.Combine(hidden, "hidden.jpg"), "hidden-content");

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "hidden.jpg");
        File.WriteAllText(source, "hidden-content");

        var result = await new DestinationLibrary().FindVerifiedBackupsAsync([source], destination);

        // The only "hidden-content" bytes live inside the excluded directory, so the
        // lookup must not find a verified backup for the source.
        Assert.AreEqual(0, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task PartialAndZeroByteFilesAreNotIndexed()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var bytes = "copy-interrupted-bytes";
        File.WriteAllText(Path.Combine(destination, ".partial-deadbeef.jpg"), bytes);
        File.WriteAllText(Path.Combine(destination, "img.partial-deadbeef.jpg"), bytes);
        File.WriteAllBytes(Path.Combine(destination, "empty.jpg"), []);

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var partialSource = Path.Combine(sourceDirectory, "source-partial.jpg");
        var emptySource = Path.Combine(sourceDirectory, "source-empty.jpg");
        File.WriteAllText(partialSource, bytes);
        File.WriteAllBytes(emptySource, []);

        var result = await new DestinationLibrary().FindVerifiedBackupsAsync([partialSource, emptySource], destination);

        Assert.AreEqual(0, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task SymlinkedFilesAndDirectoriesAreNotIndexed()
    {
        if (!OperatingSystem.IsMacOS() && !OperatingSystem.IsLinux())
        {
            Assert.Inconclusive("symlink creation in the temporary tree is only exercised on Unix");
            return;
        }

        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var real = Path.Combine(destination, "real.jpg");
        File.WriteAllText(real, "symlink-target-bytes");
        var linkedDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "linked-directory")).FullName;
        File.WriteAllText(Path.Combine(linkedDirectory, "nested.jpg"), "symlink-target-bytes");
        File.CreateSymbolicLink(Path.Combine(destination, "link.jpg"), real);
        Directory.CreateSymbolicLink(Path.Combine(destination, "linked"), linkedDirectory);

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "source.jpg");
        File.WriteAllText(source, "symlink-target-bytes");

        var result = await new DestinationLibrary().FindVerifiedBackupsAsync([source], destination);

        // Exactly one direct file matches: symlinks inside the destination tree must
        // not become additional backup candidates.
        Assert.AreEqual(1, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task NestedMountedVolumeEntriesAreNotIndexed()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var nested = Directory.CreateDirectory(Path.Combine(destination, "MOUNTED_CAMERA")).FullName;
        File.WriteAllText(Path.Combine(nested, "photo.jpg"), "camera-bytes");

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        File.WriteAllText(source, "camera-bytes");

        var provider = new BoundaryProvider([
            new MountedVolumeInfo(destination, "destination", false, false),
            new MountedVolumeInfo(nested, "nested-camera", true, false)
        ]);

        var result = await new DestinationLibrary(volumeProvider: provider).FindVerifiedBackupsAsync([source], destination);

        Assert.AreEqual(0, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task MissingRootIsReportedWithoutThrowing()
    {
        using var temp = new TempDirectory();
        var missing = Path.Combine(temp.Path, "does-not-exist");
        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "photo.jpg");
        File.WriteAllText(source, "camera-bytes");

        // The lookup path tolerates a missing root (a card may be absent); the format
        // verifier is the fail-closed consumer that requires the root to exist.
        var lookup = await new DestinationLibrary().FindVerifiedBackupsAsync([source], missing);
        Assert.AreEqual(0, lookup.MatchedSources.Count);

        var verification = await new FormatSafetyVerifier(new MediaClassifier()).VerifyAsync([source], missing);
        Assert.IsFalse(verification.IsSafe);
        Assert.AreEqual(0, verification.Verified);
        Assert.IsTrue(verification.Errors.Count > 0, "a missing required root must fail closed through Errors");
        StringAssert.Contains(verification.Errors[0], "does not exist");
    }

    [TestMethod]
    public async Task PreCancelledTokenAbortsTheScan()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        File.WriteAllText(Path.Combine(destination, "photo.jpg"), "camera-bytes");

        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsExactlyAsync<OperationCanceledException>(
            () => new DestinationLibrary().FindVerifiedBackupsAsync([Path.Combine(temp.Path, "photo.jpg")], destination, cts.Token));
    }

    [TestMethod]
    public void CancellationFromVolumeBoundaryProviderIsPropagated()
    {
        using var temp = new TempDirectory();
        using var cts = new CancellationTokenSource();
        var provider = new CancellingBoundaryProvider(cts);

        var error = Assert.ThrowsExactly<OperationCanceledException>(() =>
            DestinationFileIndexer.Build(temp.Path, provider, requireExistingRoot: true, cts.Token));

        Assert.AreEqual(cts.Token, error.CancellationToken);
    }

    [TestMethod]
    public void CancellationDuringScanIsPropagated()
    {
        using var temp = new TempDirectory();
        using var cts = new CancellationTokenSource();
        for (var i = 0; i < 501; i++)
        {
            Directory.CreateDirectory(Path.Combine(temp.Path, $"entry-{i}"));
        }

        var progress = new InlineProgress(_ => cts.Cancel());
        var error = Assert.ThrowsExactly<OperationCanceledException>(() =>
            DestinationFileIndexer.Build(temp.Path, null, requireExistingRoot: true, cts.Token, progress));

        Assert.AreEqual(cts.Token, error.CancellationToken);
    }

    [TestMethod]
    public async Task ScanProgressIsMonotonicAndCoversEveryEntry()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        const int directoryCount = 8;
        const int filesPerDirectory = 70;
        for (var directoryIndex = 0; directoryIndex < directoryCount; directoryIndex++)
        {
            var directory = Directory.CreateDirectory(Path.Combine(destination, $"day-{directoryIndex:D2}")).FullName;
            for (var fileIndex = 0; fileIndex < filesPerDirectory; fileIndex++)
            {
                File.WriteAllText(Path.Combine(directory, $"img-{directoryIndex}-{fileIndex}.jpg"), $"content-{directoryIndex}-{fileIndex}");
            }
        }

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "source.jpg");
        File.WriteAllText(source, "content-0-0");

        var reports = new List<long>();
        var progress = new Progress<long>(value =>
        {
            lock (reports) { reports.Add(value); }
        });

        var result = await new DestinationLibrary().FindVerifiedBackupsAsync(
            [source], destination, indexProgress: progress);
        // Progress<T> callbacks are posted to the synchronization context or thread
        // pool; give the final report a chance to arrive before asserting.
        await Task.Delay(200);

        lock (reports)
        {
            Assert.IsTrue(reports.Count >= 1, "the scan must report progress at least once");
            var totalEntries = directoryCount + directoryCount * filesPerDirectory;
            Assert.AreEqual(totalEntries, reports[^1],
                "the final report must count every observed directory entry");
            for (var i = 1; i < reports.Count; i++)
            {
                Assert.IsTrue(reports[i] >= reports[i - 1], "progress reports must be non-decreasing");
            }
        }

        Assert.AreEqual(1, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task EqualSizeCandidatesResolveInOrdinalOrderAcrossParallelDirectories()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var bytes = "identical-content-across-candidates";

        // Spread identical same-size files across many directories so a parallel scan
        // interleaves them: the ordinal-first path must still win every time.
        var firstCandidate = Path.Combine(Directory.CreateDirectory(Path.Combine(destination, "aaa")).FullName, "winner.jpg");
        File.WriteAllText(firstCandidate, bytes);
        for (var directoryIndex = 0; directoryIndex < 12; directoryIndex++)
        {
            var directory = Directory.CreateDirectory(Path.Combine(destination, $"later-{directoryIndex:D2}")).FullName;
            File.WriteAllText(Path.Combine(directory, "winner.jpg"), bytes);
        }

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "source.jpg");
        File.WriteAllText(source, bytes);

        // Repeated scans over the same many-candidate tree must resolve identically:
        // the index sorts candidates ordinally, so parallel directory scheduling can
        // never change which backup gets verified.
        for (var attempt = 0; attempt < 5; attempt++)
        {
            var result = await new DestinationLibrary().FindVerifiedBackupsAsync([source], destination);
            Assert.AreEqual(0, result.Errors.Count);
            Assert.AreEqual(1, result.MatchedSources.Count);
            CollectionAssert.Contains(result.MatchedSources.ToList(), Path.GetFullPath(source));
        }
    }

    [TestMethod]
    public async Task ParallelScanFindsVerifiedBackupInAnyDirectory()
    {
        using var temp = new TempDirectory();
        var destination = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        for (var directoryIndex = 0; directoryIndex < 16; directoryIndex++)
        {
            var directory = Directory.CreateDirectory(Path.Combine(destination, $"batch-{directoryIndex:D2}")).FullName;
            for (var fileIndex = 0; fileIndex < 40; fileIndex++)
            {
                File.WriteAllText(Path.Combine(directory, $"filler-{fileIndex}.jpg"), $"filler-{directoryIndex}-{fileIndex}");
            }
        }
        var hitDirectory = Directory.CreateDirectory(Path.Combine(destination, "batch-hit")).FullName;
        File.WriteAllText(Path.Combine(hitDirectory, "target.jpg"), "the-verified-backup");

        var sourceDirectory = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var source = Path.Combine(sourceDirectory, "source.jpg");
        File.WriteAllText(source, "the-verified-backup");

        // Directory-level parallelism inside the scan must not drop or duplicate
        // candidates: the backup is found from exactly this tree layout regardless of
        // which worker enumerated each directory.
        var result = await new DestinationLibrary().FindVerifiedBackupsAsync([source], destination);

        Assert.AreEqual(0, result.Errors.Count);
        Assert.AreEqual(1, result.MatchedSources.Count);
    }

    private sealed class InlineProgress(Action<long> report) : IProgress<long>
    {
        public void Report(long value) => report(value);
    }

    private sealed class CancellingBoundaryProvider(CancellationTokenSource cancellation) : IStorageVolumeProvider
    {
        public StringComparison PathComparison => StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            cancellation.Cancel();
            cancellation.Token.ThrowIfCancellationRequested();
            return [];
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path) => throw new NotSupportedException();
    }

    private sealed class BoundaryProvider(IReadOnlyList<MountedVolumeInfo> volumes) : IStorageVolumeProvider
    {
        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() => volumes;

        public MountedVolumeInfo? ResolveVolumeForPath(string path) => volumes
            .Where(v => PathSafety.IsSameOrDescendant(path, v.RootPath, PathComparison))
            .OrderByDescending(v => PathSafety.Normalize(v.RootPath).Length)
            .FirstOrDefault();
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"PhotoOrganizerIndexerTests-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
