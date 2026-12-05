using System.Collections.Concurrent;

namespace PhotoOrganizer.Core;

/// <summary>
/// Memoizes direct-filesystem path validations for a single lookup or verification
/// invocation, mirroring the lifetime of AsyncHashCache. Only the cheap pre-hash
/// candidate validation may use this cache: it exists to avoid re-walking every
/// path component once per (source, candidate) pair. The re-validations after a
/// hash read or a durable synchronization must NEVER go through this cache,
/// because they are what closes the replacement race window.
/// </summary>
internal sealed class PathValidationCache
{
    private readonly ConcurrentDictionary<string, Lazy<(bool Valid, string? Error)>> _entries =
        new(PathComparer.Instance);

    public (bool Valid, string? Error) Validate(string path)
    {
        var entry = _entries.GetOrAdd(
            path,
            candidate => new Lazy<(bool Valid, string? Error)>(
                () => ValidateCore(candidate),
                LazyThreadSafetyMode.ExecutionAndPublication));
        return entry.Value;
    }

    private static (bool Valid, string? Error) ValidateCore(string path) =>
        PathSafety.TryValidateDirectFilesystemPath(path, out var error)
            ? (true, null)
            : (false, error);
}
