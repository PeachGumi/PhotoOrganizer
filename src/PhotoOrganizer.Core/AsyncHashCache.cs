using System.Collections.Concurrent;

namespace PhotoOrganizer.Core;

/// <summary>A destination hash and whether it was read from the file during this call.</summary>
internal sealed record CachedHash(string Sha256, bool Fresh);

/// <summary>
/// Lazily computes one destination prefilter hash per path for a single lookup
/// or verification call. A Lazy wrapper is required because ConcurrentDictionary
/// value factories can run more than once under contention. When a persistent
/// store is supplied, unchanged files reuse the stored hash (Fresh = false); such
/// a hash may only exclude a candidate, so callers must use GetFreshAsync before
/// accepting an equal stored hash.
/// </summary>
internal sealed class AsyncHashCache
{
    private readonly IFileHasher _hasher;
    private readonly DestinationHashStore? _store;
    private readonly ConcurrentDictionary<string, Lazy<Task<CachedHash>>> _entries =
        new(PathComparer.Instance);
    private readonly ConcurrentDictionary<string, Lazy<Task<string>>> _fresh =
        new(PathComparer.Instance);

    public AsyncHashCache(IFileHasher hasher, DestinationHashStore? store = null)
    {
        _hasher = hasher;
        _store = store;
    }

    public Task<CachedHash> GetAsync(string path, CancellationToken cancellationToken)
    {
        var entry = _entries.GetOrAdd(
            path,
            candidate => new Lazy<Task<CachedHash>>(
                () => LoadAsync(candidate, cancellationToken),
                LazyThreadSafetyMode.ExecutionAndPublication));
        return entry.Value;
    }

    public Task<string> GetFreshAsync(string path, CancellationToken cancellationToken)
    {
        var entry = _fresh.GetOrAdd(
            path,
            candidate => new Lazy<Task<string>>(
                () => HashAndRememberAsync(candidate, cancellationToken),
                LazyThreadSafetyMode.ExecutionAndPublication));
        return entry.Value;
    }

    private async Task<CachedHash> LoadAsync(string path, CancellationToken cancellationToken)
    {
        if (_store is not null)
        {
            var info = new FileInfo(path);
            if (info.Exists && _store.TryGet(path, info.Length, info.LastWriteTimeUtc, out var stored))
            {
                return new CachedHash(stored, false);
            }
        }

        return new CachedHash(await GetFreshAsync(path, cancellationToken).ConfigureAwait(false), true);
    }

    private async Task<string> HashAndRememberAsync(string path, CancellationToken cancellationToken)
    {
        var before = _store is null ? null : new FileInfo(path);
        var hash = await _hasher.Sha256Async(path, cancellationToken).ConfigureAwait(false);

        if (_store is not null && before is { Exists: true })
        {
            // Only remember the hash when the file did not visibly change while it was read.
            var after = new FileInfo(path);
            if (after.Exists && after.Length == before.Length && after.LastWriteTimeUtc == before.LastWriteTimeUtc)
            {
                _store.Put(path, before.Length, before.LastWriteTimeUtc, hash);
            }
        }

        return hash;
    }
}
