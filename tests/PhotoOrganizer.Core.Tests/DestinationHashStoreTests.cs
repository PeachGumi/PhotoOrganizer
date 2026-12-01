using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class DestinationHashStoreTests
{
    [TestMethod]
    public async Task SecondLookup_ReusesStoredHashes_ForNonMatchingCandidates()
    {
        using var temp = new TempTree();
        var source = temp.Write("card/DSC_0001.ARW", "AAAA");
        var other1 = temp.Write("library/2026/a/DSC_0100.ARW", "BBBB");
        var other2 = temp.Write("library/2026/b/DSC_0200.ARW", "CCCC");
        IReadOnlyDictionary<string, DestinationHashEntry>? saved = null;
        var hasher = new CountingHasher();

        var first = await new DestinationLibrary(hasher: hasher, hashStore: new DestinationHashStore(persist: s => saved = s))
            .FindVerifiedBackupsAsync([source], temp.Path("library"));
        Assert.AreEqual(0, first.MatchedSources.Count);
        Assert.AreEqual(1, hasher.CountFor(other1));
        Assert.AreEqual(1, hasher.CountFor(other2));

        // A new store built from the persisted snapshot stands in for an app restart.
        Assert.IsNotNull(saved);
        var second = await new DestinationLibrary(hasher: hasher, hashStore: new DestinationHashStore(saved))
            .FindVerifiedBackupsAsync([source], temp.Path("library"));
        Assert.AreEqual(0, second.MatchedSources.Count);
        Assert.AreEqual(1, hasher.CountFor(other1), "unchanged candidate must not be read again");
        Assert.AreEqual(1, hasher.CountFor(other2), "unchanged candidate must not be read again");
    }

    [TestMethod]
    public async Task StoredEqualHash_IsReReadBeforeCountingAsBackup()
    {
        using var temp = new TempTree();
        var source = temp.Write("card/DSC_0001.ARW", "AAAA");
        var candidate = temp.Write("library/DSC_0001.ARW", "ZZZZ");
        var store = new DestinationHashStore();
        var info = new FileInfo(candidate);
        // Simulate a stale entry claiming the candidate equals the source.
        store.Put(candidate, info.Length, info.LastWriteTimeUtc, await new Sha256FileHasher().Sha256Async(source));

        var result = await new DestinationLibrary(hashStore: store)
            .FindVerifiedBackupsAsync([source], temp.Path("library"));

        Assert.AreEqual(0, result.MatchedSources.Count);
    }

    [TestMethod]
    public async Task StoredEqualHash_ConfirmedByFreshRead_CountsAsBackup()
    {
        using var temp = new TempTree();
        var source = temp.Write("card/DSC_0001.ARW", "AAAA");
        var candidate = temp.Write("library/DSC_0001.ARW", "AAAA");
        IReadOnlyDictionary<string, DestinationHashEntry>? saved = null;
        await new DestinationLibrary(hashStore: new DestinationHashStore(persist: s => saved = s))
            .FindVerifiedBackupsAsync([source], temp.Path("library"));
        var hasher = new CountingHasher();

        var result = await new DestinationLibrary(hasher: hasher, hashStore: new DestinationHashStore(saved))
            .FindVerifiedBackupsAsync([source], temp.Path("library"));

        CollectionAssert.Contains(result.MatchedSources.ToList(), Path.GetFullPath(source));
        Assert.AreEqual(1, hasher.CountFor(candidate), "a stored equal hash must be confirmed by reading the file");
    }

    [TestMethod]
    public async Task ChangedFile_IsHashedAgain()
    {
        using var temp = new TempTree();
        var source = temp.Write("card/DSC_0001.ARW", "AAAA");
        var candidate = temp.Write("library/DSC_0100.ARW", "BBBB");
        var store = new DestinationHashStore();
        var hasher = new CountingHasher();
        await new DestinationLibrary(hasher: hasher, hashStore: store).FindVerifiedBackupsAsync([source], temp.Path("library"));

        File.WriteAllText(candidate, "AAAA");
        File.SetLastWriteTimeUtc(candidate, DateTime.UtcNow.AddMinutes(5));
        var result = await new DestinationLibrary(hasher: hasher, hashStore: store)
            .FindVerifiedBackupsAsync([source], temp.Path("library"));

        Assert.AreEqual(2, hasher.CountFor(candidate));
        Assert.AreEqual(1, result.MatchedSources.Count);
    }

    private sealed class CountingHasher : IFileHasher
    {
        private readonly Sha256FileHasher _inner = new();
        private readonly Dictionary<string, int> _counts = new(StringComparer.Ordinal);

        public int CountFor(string path)
        {
            lock (_counts) return _counts.GetValueOrDefault(Path.GetFullPath(path));
        }

        public Task<string> Sha256Async(string path, CancellationToken cancellationToken = default)
        {
            lock (_counts)
            {
                var key = Path.GetFullPath(path);
                _counts[key] = _counts.GetValueOrDefault(key) + 1;
            }
            return _inner.Sha256Async(path, cancellationToken);
        }
    }

    private sealed class TempTree : IDisposable
    {
        public TempTree()
        {
            Root = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"PhotoOrganizerHashStore-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Root);
        }

        public string Root { get; }

        public string Path(string relative) => System.IO.Path.Combine(Root, relative);

        public string Write(string relative, string content)
        {
            var full = Path(relative);
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(full)!);
            File.WriteAllText(full, content);
            return full;
        }

        public void Dispose()
        {
            try { Directory.Delete(Root, recursive: true); } catch { }
        }
    }
}
