namespace PhotoOrganizer.Core;

public sealed record BackupLookupResult(
    IReadOnlySet<string> MatchedSources,
    IReadOnlyList<string> Errors)
{
    /// <summary>
    /// The destination index built for this lookup. Final verification reuses it
    /// (augmented with this run's copy results) instead of rescanning the library;
    /// a stale index can only hide candidates, and every match is still proven by
    /// a fresh post-durability SHA-256 read.
    /// </summary>
    internal DestinationFileIndex? FileIndex { get; init; }
}

public sealed class DestinationLibrary
{
    private readonly IStorageVolumeProvider? _volumeProvider;
    private readonly IFileHasher _hasher;
    private readonly int _maxDegreeOfParallelism;
    private readonly DestinationHashStore? _hashStore;

    public DestinationLibrary(
        IStorageVolumeProvider? volumeProvider = null,
        IFileHasher? hasher = null,
        int maxDegreeOfParallelism = 1,
        DestinationHashStore? hashStore = null)
    {
        if (maxDegreeOfParallelism <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(maxDegreeOfParallelism),
                maxDegreeOfParallelism,
                "The maximum degree of parallelism must be positive.");
        }

        _volumeProvider = volumeProvider;
        _hasher = hasher ?? new Sha256FileHasher();
        _maxDegreeOfParallelism = maxDegreeOfParallelism;
        _hashStore = hashStore;
    }

    public async Task<BackupLookupResult> FindVerifiedBackupsAsync(
        IEnumerable<string> sourceFiles,
        string destinationRoot,
        CancellationToken cancellationToken = default,
        IProgress<long>? indexProgress = null)
    {
        try
        {
            return await FindVerifiedBackupsCoreAsync(sourceFiles, destinationRoot, cancellationToken, indexProgress)
                .ConfigureAwait(false);
        }
        finally
        {
            _hashStore?.Save();
        }
    }

    private async Task<BackupLookupResult> FindVerifiedBackupsCoreAsync(
        IEnumerable<string> sourceFiles,
        string destinationRoot,
        CancellationToken cancellationToken,
        IProgress<long>? indexProgress)
    {
        var destinationIndex = DestinationFileIndexer.Build(
            destinationRoot,
            _volumeProvider,
            requireExistingRoot: false,
            cancellationToken: cancellationToken,
            progress: indexProgress);
        var errors = destinationIndex.Errors.ToList();
        var destinationHashCache = new AsyncHashCache(_hasher, _hashStore);
        // Memoizes only the pre-hash candidate path validations within this
        // invocation. The post-hash re-validation in LookupSourceAsync never uses it.
        var validationCache = new PathValidationCache();
        var sources = sourceFiles
            .Select(Path.GetFullPath)
            .Distinct(PathComparer.Instance)
            .ToArray();
        var results = new LookupResult[sources.Length];

        if (_maxDegreeOfParallelism == 1)
        {
            for (var sourceIndex = 0; sourceIndex < sources.Length; sourceIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                results[sourceIndex] = await LookupSourceAsync(
                    sources[sourceIndex],
                    destinationIndex.FilesBySize,
                    destinationHashCache,
                    validationCache,
                    cancellationToken).ConfigureAwait(false);
            }
        }
        else
        {
            var options = new ParallelOptions
            {
                CancellationToken = cancellationToken,
                MaxDegreeOfParallelism = _maxDegreeOfParallelism
            };

            await Parallel.ForEachAsync(
                Enumerable.Range(0, sources.Length),
                options,
                async (sourceIndex, token) =>
                {
                    results[sourceIndex] = await LookupSourceAsync(
                        sources[sourceIndex],
                        destinationIndex.FilesBySize,
                        destinationHashCache,
                        validationCache,
                        token).ConfigureAwait(false);
                }).ConfigureAwait(false);
        }

        var matched = new HashSet<string>(PathComparer.Instance);
        for (var sourceIndex = 0; sourceIndex < results.Length; sourceIndex++)
        {
            var result = results[sourceIndex];
            if (result.Matched) matched.Add(sources[sourceIndex]);
            errors.AddRange(result.Errors);
        }

        return new BackupLookupResult(matched, errors) { FileIndex = destinationIndex };
    }

    private async Task<LookupResult> LookupSourceAsync(
        string source,
        Dictionary<long, List<string>> filesBySize,
        AsyncHashCache destinationHashCache,
        PathValidationCache validationCache,
        CancellationToken cancellationToken)
    {
        var errors = new List<string>();

        try
        {
            cancellationToken.ThrowIfCancellationRequested();

            var sourceInfo = new FileInfo(source);
            if (!sourceInfo.Exists || sourceInfo.Length <= 0)
            {
                return new LookupResult(false, errors);
            }

            if (!PathSafety.TryValidateDirectFilesystemPath(source, out var sourcePathError))
            {
                errors.Add($"{source}: source path is not direct: {sourcePathError}");
                return new LookupResult(false, errors);
            }

            // Size is only a cheap prefilter. If no destination file has the same
            // size there is no possible byte-identical backup, so avoid reading the
            // source solely to compute a SHA-256 that cannot match anything.
            if (!filesBySize.TryGetValue(sourceInfo.Length, out var candidates))
            {
                return new LookupResult(false, errors);
            }

            var sourceHash = await _hasher
                .Sha256Async(source, cancellationToken)
                .ConfigureAwait(false);

            foreach (var candidate in candidates)
            {
                cancellationToken.ThrowIfCancellationRequested();

                // Pre-hash validation is memoized within this invocation only. Any
                // replacement after this point is caught by the unmemoized re-validation
                // after hashing, before the candidate can prove a backup.
                string? candidatePathError;
                var preValidation = validationCache.Validate(candidate);
                if (!preValidation.Valid)
                {
                    errors.Add($"{candidate}: destination path is not direct: {preValidation.Error}");
                    continue;
                }

                if (PathComparer.Instance.Equals(Path.GetFullPath(candidate), source)) continue;

                try
                {
                    // A destination file may be compared with several source files in
                    // one lookup. A hash remembered from an earlier import can only rule
                    // the candidate out; an equal remembered hash is re-read below.
                    var candidateHash = await destinationHashCache
                        .GetAsync(candidate, cancellationToken)
                        .ConfigureAwait(false);

                    if (string.Equals(sourceHash, candidateHash.Sha256, StringComparison.Ordinal))
                    {
                        if (!candidateHash.Fresh)
                        {
                            var freshHash = await destinationHashCache
                                .GetFreshAsync(candidate, cancellationToken)
                                .ConfigureAwait(false);
                            if (!string.Equals(sourceHash, freshHash, StringComparison.Ordinal)) continue;
                        }

                        // The hash task may have outlived the first path check and
                        // read through a replacement alias. Re-check before a
                        // duplicate lookup can report a source alias as a backup.
                        if (!PathSafety.TryValidateDirectFilesystemPath(candidate, out candidatePathError))
                        {
                            errors.Add($"{candidate}: destination path changed during hashing: {candidatePathError}");
                            continue;
                        }

                        return new LookupResult(true, errors);
                    }
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    errors.Add($"{candidate}: {ex.Message}");
                }
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            errors.Add($"{source}: {ex.Message}");
        }

        return new LookupResult(false, errors);
    }

    private sealed record LookupResult(bool Matched, IReadOnlyList<string> Errors);
}
