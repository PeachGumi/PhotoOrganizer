using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class PathValidationMemoizationTests
{
    // R3: within one lookup invocation the pre-hash candidate path validation is
    // memoized. The hook flips the candidate into a symlink while the SECOND
    // source is being hashed, after the first source already proved the candidate.
    // Without memoization the second source's pre-validation re-walks the path,
    // sees the symlink, and reports "not direct". With memoization the validated
    // result is reused, so no such error may appear.
    [TestMethod]
    public async Task Lookup_PreValidatesSharedCandidateOnlyOncePerInvocation()
    {
        using var temp = new TempDirectory();
        var source1 = temp.WriteSource("one.jpg", "same-payload");
        var source2 = temp.WriteSource("two.jpg", "same-payload");
        var candidate = temp.WriteDestination("existing.jpg", "same-payload");
        var hasher = new SymlinkFlippingHasher(source2, candidate);

        var result = await new DestinationLibrary(hasher: hasher, maxDegreeOfParallelism: 1)
            .FindVerifiedBackupsAsync([source1, source2], temp.Destination);

        Assert.AreEqual(1, result.MatchedSources.Count,
            "The first source is proven before the symlink race and must stay matched.");
        Assert.IsTrue(result.MatchedSources.Contains(Path.GetFullPath(source1)));
        Assert.IsFalse(
            result.Errors.Any(error => error.Contains("not direct", StringComparison.Ordinal)),
            "Pre-hash candidate validation must be memoized within one lookup invocation. Errors: "
            + string.Join(" | ", result.Errors));
    }

    // R3: same memoization contract for the final verifier. A symlink planted
    // mid-invocation must not surface through the memoized pre-validation.
    [TestMethod]
    public async Task Verifier_PreValidatesSharedCandidateOnlyOncePerInvocation()
    {
        using var temp = new TempDirectory();
        var source1 = temp.WriteSource("one.jpg", "same-payload");
        var source2 = temp.WriteSource("two.jpg", "same-payload");
        var candidate = temp.WriteDestination("existing.jpg", "same-payload");
        var hasher = new SymlinkFlippingHasher(source2, candidate);

        var result = await new FormatSafetyVerifier(
                new MediaClassifier(),
                hasher: hasher,
                durability: new PassthroughDurabilityService(),
                maxDegreeOfParallelism: 1)
            .VerifyAsync([source1, source2], temp.Destination);

        Assert.IsFalse(result.IsSafe);
        Assert.AreEqual(1, result.Verified,
            "The first source is proven before the symlink race and must stay verified.");
        Assert.IsFalse(
            result.Errors.Any(error => error.Contains("not direct", StringComparison.Ordinal)),
            "Pre-hash candidate validation must be memoized within one verification invocation. Errors: "
            + string.Join(" | ", result.Errors));
    }

    // Safety invariant (fixed, passes before and after R3): the re-validation
    // after durable synchronization is NOT memoized. The durability hook plants
    // the symlink during the first match's durable commit, and the verifier must
    // still reject the candidate.
    [TestMethod]
    public async Task Verifier_PostDurabilityRevalidationIsNeverMemoized()
    {
        using var temp = new TempDirectory();
        var source1 = temp.WriteSource("one.jpg", "same-payload");
        var source2 = temp.WriteSource("two.jpg", "same-payload");
        var candidate = temp.WriteDestination("existing.jpg", "same-payload");
        var durability = new SymlinkFlippingDurabilityService(candidate);

        var result = await new FormatSafetyVerifier(
                new MediaClassifier(),
                durability: durability,
                maxDegreeOfParallelism: 1)
            .VerifyAsync([source1, source2], temp.Destination);

        Assert.IsFalse(result.IsSafe,
            "A candidate symlinked during durable verification must never approve reuse.");
        Assert.AreEqual(0, result.Verified);
        Assert.IsTrue(
            result.Errors.Any(error => error.Contains("changed during durable verification", StringComparison.Ordinal)),
            "The unmemoized post-durability re-validation must detect the planted symlink. Errors: "
            + string.Join(" | ", result.Errors));
    }

    // Safety invariant for the duplicate lookup: the post-hash re-validation is
    // NOT memoized either. The symlink is planted while the candidate itself is
    // hashed, so only the re-validation afterwards can catch it.
    [TestMethod]
    public async Task Lookup_PostHashRevalidationIsNeverMemoized()
    {
        using var temp = new TempDirectory();
        var source1 = temp.WriteSource("one.jpg", "same-payload");
        var source2 = temp.WriteSource("two.jpg", "same-payload");
        var candidate = temp.WriteDestination("existing.jpg", "same-payload");
        var hasher = new SymlinkFlippingHasher(candidate, candidate);

        var result = await new DestinationLibrary(hasher: hasher, maxDegreeOfParallelism: 1)
            .FindVerifiedBackupsAsync([source1, source2], temp.Destination);

        Assert.AreEqual(0, result.MatchedSources.Count,
            "A candidate symlinked during hashing must never prove a backup.");
        Assert.IsTrue(
            result.Errors.Any(error => error.Contains("changed during hashing", StringComparison.Ordinal)),
            "The unmemoized post-hash re-validation must detect the planted symlink. Errors: "
            + string.Join(" | ", result.Errors));
    }

    private sealed class SymlinkFlippingHasher : IFileHasher
    {
        private readonly string _triggerPath;
        private readonly string _symlinkTarget;
        private bool _flipped;

        public SymlinkFlippingHasher(string triggerPath, string symlinkTarget)
        {
            _triggerPath = Path.GetFullPath(triggerPath);
            _symlinkTarget = symlinkTarget;
        }

        public async Task<string> Sha256Async(string path, CancellationToken cancellationToken = default)
        {
            // Compute the real hash first, then flip the directory entry. The caller
            // therefore receives correct bytes while every later path validation or
            // read observes the symlink, simulating a mid-invocation replacement race.
            var hash = await Hashing.Sha256Async(path, cancellationToken);

            if (!_flipped && string.Equals(Path.GetFullPath(path), _triggerPath, StringComparison.Ordinal))
            {
                _flipped = true;
                File.Delete(_symlinkTarget);
                File.CreateSymbolicLink(_symlinkTarget, Path.GetTempPath());
            }

            return hash;
        }
    }

    private sealed class SymlinkFlippingDurabilityService(string symlinkTarget) : IFileDurabilityService
    {
        private bool _flipped;

        public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc) =>
            throw new NotSupportedException();

        public DurabilityResult EnsureDurable(string filePath)
        {
            if (!_flipped)
            {
                _flipped = true;
                File.Delete(symlinkTarget);
                File.CreateSymbolicLink(symlinkTarget, Path.GetTempPath());
            }

            return new DurabilityResult(true);
        }
    }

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
            Root = Path.Combine(Path.GetTempPath(), "PhotoOrganizerPathMemoTests-" + Guid.NewGuid().ToString("N"));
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
