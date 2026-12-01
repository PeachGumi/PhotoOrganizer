using System.Collections.Concurrent;

namespace PhotoOrganizer.Core;

/// <summary>A remembered destination hash, valid only while size and last-write time are unchanged.</summary>
public sealed record DestinationHashEntry(long Size, long LastWriteTicks, string Sha256);

/// <summary>
/// Remembers destination SHA-256 values between imports, keyed by path, size and
/// last-write time. A stored hash is only a prefilter that can rule a same-size
/// candidate out without reading it over the network. It never proves a match:
/// callers must confirm any equal hash with a fresh read before relying on it.
/// Persistence is supplied by the host so Core performs no settings-file I/O.
/// </summary>
public sealed class DestinationHashStore
{
    private readonly ConcurrentDictionary<string, DestinationHashEntry> _entries = new(PathComparer.Instance);
    private readonly Action<IReadOnlyDictionary<string, DestinationHashEntry>>? _persist;
    private readonly object _saveLock = new();
    private int _dirty;

    public DestinationHashStore(
        IReadOnlyDictionary<string, DestinationHashEntry>? initial = null,
        Action<IReadOnlyDictionary<string, DestinationHashEntry>>? persist = null)
    {
        _persist = persist;
        if (initial is null) return;
        foreach (var (path, entry) in initial)
        {
            if (entry is not null && !string.IsNullOrEmpty(entry.Sha256)) _entries[path] = entry;
        }
    }

    public int Count => _entries.Count;

    public bool TryGet(string path, long size, DateTime lastWriteUtc, out string sha256)
    {
        if (_entries.TryGetValue(path, out var entry)
            && entry.Size == size
            && entry.LastWriteTicks == lastWriteUtc.Ticks)
        {
            sha256 = entry.Sha256;
            return true;
        }

        sha256 = string.Empty;
        return false;
    }

    public void Put(string path, long size, DateTime lastWriteUtc, string sha256)
    {
        _entries[path] = new DestinationHashEntry(size, lastWriteUtc.Ticks, sha256);
        Interlocked.Exchange(ref _dirty, 1);
    }

    public void Save()
    {
        if (_persist is null || Interlocked.Exchange(ref _dirty, 0) == 0) return;

        lock (_saveLock)
        {
            try
            {
                _persist(new Dictionary<string, DestinationHashEntry>(_entries, StringComparer.Ordinal));
            }
            catch
            {
                // Losing the cache only costs speed on the next import.
                Interlocked.Exchange(ref _dirty, 1);
            }
        }
    }
}
