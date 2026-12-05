using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class VerificationIndexReuseTests
{
    // R1 core: the verifier must trust the index carried over from the lookup
    // phase plus the paths copied during this run, never rescanning the library.
    // The copied file lives inside a dot-prefixed (hidden) directory, which the
    // library indexer always skips. A rescan can therefore NEVER see it, so a
    // safe result is only possible when the copy results are merged into the index.
    [TestMethod]
    public async Task VerifyAsyncUsesCopiedPathsInsteadOfRescanningLibrary()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var hidden = Directory.CreateDirectory(Path.Combine(temp.Destination, ".hidden")).FullName;
        var copied = Path.Combine(hidden, "photo.jpg");
        File.WriteAllText(copied, "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, [copied]);

        Assert.IsTrue(result.IsSafe, string.Join(" | ", result.Errors));
        Assert.AreEqual(1, result.Verified);
    }

    // A pre-existing destination file captured by the lookup-time index must
    // still be found when the verifier is fed that index (the normal R1 path:
    // index from FindVerifiedBackupsAsync, no new copies needed for this source).
    [TestMethod]
    public async Task VerifyAsyncServesPreExistingFilesFromCarriedIndex()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var existing = temp.WriteDestination("archive.jpg", "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        File.Delete(existing); // prove the scan result is not re-observed: stale candidate only
        File.WriteAllText(existing, "same-payload"); // restore identical bytes (index entry is size-only)

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, []);

        Assert.IsTrue(result.IsSafe, string.Join(" | ", result.Errors));
    }

    // Fail-closed: a copy that is deleted before verification must leave the
    // source unverified. The stale index entry must not count as proof.
    [TestMethod]
    public async Task CopiedFileDeletedBeforeVerificationFailsClosed()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var copied = temp.WriteDestination("photo.jpg", "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        File.Delete(copied);

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, [copied]);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
        Assert.AreEqual(1, result.UnverifiedFiles.Count);
    }

    // Fail-closed: a copy replaced by different same-size bytes before
    // verification is detected by the real SHA-256 re-read, not by the index.
    [TestMethod]
    public async Task CopiedFileReplacedBeforeVerificationFailsClosed()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var copied = temp.WriteDestination("photo.jpg", "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        File.WriteAllText(copied, "DIFFERENT!!"); // same length, different bytes

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, [copied]);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
    }

    // Fail-closed: scan errors observed during the lookup must propagate into
    // verification instead of being re-scanned away.
    [TestMethod]
    public async Task LookupIndexErrorsAreCarriedIntoFailClosedVerification()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var copied = temp.WriteDestination("photo.jpg", "same-payload");

        var errorIndex = new DestinationFileIndex([], ["simulated scan error"]);
        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, errorIndex, [copied]);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
        Assert.IsTrue(result.Errors.Any(error => error.Contains("simulated scan error", StringComparison.Ordinal)));
    }

    // The destination root existence check must remain even when the scan is
    // skipped: a missing root can never produce a safe verification.
    [TestMethod]
    public async Task MissingDestinationRootStillFailsClosedWithCarriedIndex()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var missingRoot = Path.Combine(temp.Root, "no-such-root");
        var errorFreeIndex = new DestinationFileIndex([], []);

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], missingRoot, CancellationToken.None, errorFreeIndex, []);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
        Assert.IsTrue(result.Errors.Count > 0, "A missing destination root must surface as an error.");
    }

    // Fail-closed for lookup-time index entries: a file present when the lookup
    // scanned the library but deleted before verification must not verify. The
    // stale index entry is only a candidate; the real read decides.
    [TestMethod]
    public async Task IndexedFileDeletedBeforeVerificationFailsClosed()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var existing = temp.WriteDestination("archive.jpg", "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        File.Delete(existing);

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, []);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
    }

    // Fail-closed for lookup-time index entries: same-size replacement bytes are
    // detected because matching always re-reads the destination by SHA-256.
    [TestMethod]
    public async Task IndexedFileReplacedBeforeVerificationFailsClosed()
    {
        using var temp = new TempDirectory();
        var source = temp.WriteSource("photo.jpg", "same-payload");
        var existing = temp.WriteDestination("archive.jpg", "same-payload");

        var baseIndex = BuildIndex(temp.Destination);
        File.WriteAllText(existing, "DIFFERENT!!"); // same length, different bytes

        var result = await new FormatSafetyVerifier(new MediaClassifier(), durability: new PassthroughDurabilityService())
            .VerifyAsync([source], temp.Destination, CancellationToken.None, baseIndex, []);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(0, result.Verified);
    }

    // Structural pin: the memoized validation cache may only serve the pre-hash
    // candidate validation. The post-hash / post-durability re-validations must
    // keep calling PathSafety directly, after the memoized call site.
    [TestMethod]
    public void ProductionCode_MemoizesOnlyPreHashCandidateValidation()
    {
        var root = FindRepositoryRoot();
        var library = File.ReadAllText(Path.Combine(root, "src", "PhotoOrganizer.Core", "DestinationLibrary.cs"));
        var verifier = File.ReadAllText(Path.Combine(root, "src", "PhotoOrganizer.Core", "FormatSafetyVerifier.cs"));

        foreach (var (name, code) in new[] { ("DestinationLibrary", library), ("FormatSafetyVerifier", verifier) })
        {
            var memoizedCount = code.Split("validationCache.Validate(candidate)", StringSplitOptions.None).Length - 1;
            Assert.AreEqual(1, memoizedCount, $"{name} must memoize the candidate validation at exactly one site.");
        }

        var libraryMemoized = library.IndexOf("validationCache.Validate(candidate)", StringComparison.Ordinal);
        var libraryRevalidation = library.IndexOf("destination path changed during hashing", StringComparison.Ordinal);
        Assert.IsTrue(libraryMemoized >= 0 && libraryRevalidation > libraryMemoized,
            "The lookup post-hash re-validation must remain after the memoized pre-validation.");
        StringAssert.Contains(library, "PathSafety.TryValidateDirectFilesystemPath(candidate, out candidatePathError)");

        var verifierMemoized = verifier.IndexOf("validationCache.Validate(candidate)", StringComparison.Ordinal);
        var verifierRevalidation = verifier.IndexOf("destination path changed during durable verification", StringComparison.Ordinal);
        Assert.IsTrue(verifierMemoized >= 0 && verifierRevalidation > verifierMemoized,
            "The verifier post-durability re-validation must remain after the memoized pre-validation.");
        StringAssert.Contains(verifier, "PathSafety.TryValidateDirectFilesystemPath(candidate, out candidatePathError)");
    }

    private static string FindRepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "PhotoOrganizer.slnx")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        Assert.Fail("Could not locate repository root containing PhotoOrganizer.slnx.");
        throw new InvalidOperationException("Unreachable after Assert.Fail.");
    }

    private static DestinationFileIndex BuildIndex(string destinationRoot) =>
        DestinationFileIndexer.Build(destinationRoot, null, requireExistingRoot: true, CancellationToken.None);

    private sealed class PassthroughDurabilityService : IFileDurabilityService
    {
        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            throw new NotSupportedException();

        public DurabilityResult EnsureDurable(string filePath) => new(true);
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Root = Path.Combine(Path.GetTempPath(), "PhotoOrganizerIndexReuseTests-" + Guid.NewGuid().ToString("N"));
            Source = Directory.CreateDirectory(Path.Combine(Root, "source")).FullName;
            Destination = Directory.CreateDirectory(Path.Combine(Root, "destination")).FullName;
        }

        public string Root { get; }
        public string Source { get; }
        public string Destination { get; }

        public string WriteSource(string fileName, string content)
        {
            var path = Path.Combine(Source, fileName);
            File.WriteAllText(path, content);
            return path;
        }

        public string WriteDestination(string fileName, string content)
        {
            var path = Path.Combine(Destination, fileName);
            File.WriteAllText(path, content);
            return path;
        }

        public void Dispose()
        {
            try { Directory.Delete(Root, recursive: true); } catch { }
        }
    }
}
