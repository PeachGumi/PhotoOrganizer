namespace PhotoOrganizer.Core;

public sealed record FormatVerificationResult(
    int Total,
    int Verified,
    IReadOnlyList<string> UnverifiedFiles,
    IReadOnlyList<string> Errors,
    bool FullSyncUnsupported = false)
{
    public bool IsSafe => Total > 0 && Verified == Total && UnverifiedFiles.Count == 0 && Errors.Count == 0;
}

public sealed class FormatSafetyVerifier
{
    private readonly MediaClassifier _classifier;
    private readonly IStorageVolumeProvider? _volumeProvider;
    private readonly IFileHasher _hasher;
    private readonly IFileDurabilityService _durability;
    private readonly int _maxDegreeOfParallelism;
    private readonly DestinationHashStore? _hashStore;

    public FormatSafetyVerifier(
        MediaClassifier classifier,
        IStorageVolumeProvider? volumeProvider = null,
        IFileHasher? hasher = null,
        IFileDurabilityService? durability = null,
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

        _classifier = classifier;
        _volumeProvider = volumeProvider;
        _hasher = hasher ?? new Sha256FileHasher();
        _durability = durability ?? new PlatformFileDurabilityService();
        _maxDegreeOfParallelism = maxDegreeOfParallelism;
        _hashStore = hashStore;
    }

    public async Task<FormatVerificationResult> VerifyAsync(
        IEnumerable<string> sourceFiles,
        string destinationRoot,
        CancellationToken cancellationToken = default)
    {
        try
        {
            return await VerifyCoreAsync(sourceFiles, destinationRoot, cancellationToken, null, null).ConfigureAwait(false);
        }
        finally
        {
            _hashStore?.Save();
        }
    }

    /// <summary>
    /// Verification entry point used by the import pipeline. The index captured by
    /// the lookup phase is reused instead of rescanning the destination library;
    /// the copy results of this run are merged in after statting each path. A
    /// stale index can only hide candidates (fail-closed), and every match is
    /// still proven by a fresh post-durability SHA-256 read.
    /// </summary>
    internal async Task<FormatVerificationResult> VerifyAsync(
        IEnumerable<string> sourceFiles,
        string destinationRoot,
        CancellationToken cancellationToken,
        DestinationFileIndex? existingIndex,
        IReadOnlyCollection<string>? additionalDestinationPaths,
        Dictionary<string, string>? verifiedSourceHashes = null)
    {
        try
        {
            return await VerifyCoreAsync(
                    sourceFiles,
                    destinationRoot,
                    cancellationToken,
                    existingIndex,
                    additionalDestinationPaths,
                    verifiedSourceHashes)
                .ConfigureAwait(false);
        }
        finally
        {
            _hashStore?.Save();
        }
    }

    private async Task<FormatVerificationResult> VerifyCoreAsync(
        IEnumerable<string> sourceFiles,
        string destinationRoot,
        CancellationToken cancellationToken,
        DestinationFileIndex? existingIndex,
        IReadOnlyCollection<string>? additionalDestinationPaths,
        Dictionary<string, string>? verifiedSourceHashes = null)
    {
        var supported = sourceFiles
            .Where(_classifier.IsSupported)
            .Select(Path.GetFullPath)
            .Distinct(PathComparer.Instance)
            .OrderBy(path => path, PathComparer.Instance)
            .ToArray();

        if (supported.Length == 0)
        {
            return new FormatVerificationResult(0, 0, [], ["No supported media exists to verify."]);
        }

        DestinationFileIndex destinationIndex;
        if (existingIndex is null)
        {
            // Standalone verification without a lookup phase: the only correct
            // index is a fresh scan of the whole destination library.
            destinationIndex = DestinationFileIndexer.Build(
                destinationRoot,
                _volumeProvider,
                requireExistingRoot: true,
                cancellationToken: cancellationToken);
        }
        else
        {
            // Import pipeline: reuse the lookup-time index. The scan errors are
            // carried over so verification stays fail-closed, and the root itself
            // is re-checked because the lookup tolerated a not-yet-existing root.
            var carriedErrors = new List<string>(existingIndex.Errors);
            ValidateDestinationRoot(destinationRoot, carriedErrors);
            destinationIndex = new DestinationFileIndex(
                MergeCopiedPaths(existingIndex.FilesBySize, additionalDestinationPaths),
                carriedErrors);
        }

        if (destinationIndex.Errors.Count > 0)
        {
            return new FormatVerificationResult(
                supported.Length,
                0,
                supported,
                destinationIndex.Errors);
        }

        var errors = new List<string>();

        // This cache is only a cheap within-invocation prefilter. A cached hash may
        // never approve reuse by itself: every source-to-destination match receives a
        // fresh durability sync and post-sync hash below.
        var destinationHashCache = new AsyncHashCache(_hasher, _hashStore);
        // Memoizes only the pre-hash candidate path validations within this
        // invocation. The post-durability re-validations never use it.
        var validationCache = new PathValidationCache();
        using var candidateLocks = new DestinationPathGate();
        var results = new SourceVerificationResult[supported.Length];

        if (_maxDegreeOfParallelism == 1)
        {
            for (var sourceIndex = 0; sourceIndex < supported.Length; sourceIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                results[sourceIndex] = await VerifySourceAsync(
                    supported[sourceIndex],
                    destinationIndex.FilesBySize,
                    destinationHashCache,
                    validationCache,
                    candidateLocks,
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
                Enumerable.Range(0, supported.Length),
                options,
                async (sourceIndex, token) =>
                {
                    results[sourceIndex] = await VerifySourceAsync(
                        supported[sourceIndex],
                        destinationIndex.FilesBySize,
                        destinationHashCache,
                        validationCache,
                        candidateLocks,
                        token).ConfigureAwait(false);
                }).ConfigureAwait(false);
        }

        var unverified = new List<string>();
        var verified = 0;
        var fullSyncUnsupported = false;
        for (var sourceIndex = 0; sourceIndex < results.Length; sourceIndex++)
        {
            var result = results[sourceIndex];
            if (result.Matched)
            {
                verified++;
                fullSyncUnsupported |= result.FlushOnly;
                if (verifiedSourceHashes is not null && result.SourceHash is not null)
                {
                    verifiedSourceHashes[supported[sourceIndex]] = result.SourceHash;
                }
            }
            else
            {
                unverified.Add(supported[sourceIndex]);
            }

            errors.AddRange(result.Errors);
        }

        return new FormatVerificationResult(supported.Length, verified, unverified, errors, fullSyncUnsupported);
    }

    // Paths come from the normalized final scan. This samples each source again;
    // it is not an atomic snapshot and never touches the destination library.
    internal async Task<string?> RecheckSourceHashesAsync(
        IEnumerable<string> sourceFiles,
        IReadOnlyDictionary<string, string> verifiedSourceHashes,
        CancellationToken cancellationToken)
    {
        foreach (var source in sourceFiles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!verifiedSourceHashes.TryGetValue(source, out var expectedHash))
            {
                return $"{source}: no verified source hash exists.";
            }

            if (!PathSafety.TryValidateDirectFilesystemPath(source, out var pathError))
            {
                return $"{source}: source path is not direct: {pathError}";
            }

            try
            {
                var currentHash = await _hasher.Sha256Async(source, cancellationToken).ConfigureAwait(false);
                if (!string.Equals(expectedHash, currentHash, StringComparison.Ordinal))
                {
                    return $"{source}: source bytes changed after durable verification.";
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException)
            {
                return $"{source}: could not re-read source bytes: {ex.Message}";
            }
        }

        return null;
    }

    private async Task<SourceVerificationResult> VerifySourceAsync(
        string source,
        Dictionary<long, List<string>> filesBySize,
        AsyncHashCache destinationHashCache,
        PathValidationCache validationCache,
        DestinationPathGate candidateLocks,
        CancellationToken cancellationToken)
    {
        var errors = new List<string>();

        try
        {
            cancellationToken.ThrowIfCancellationRequested();

            var sourceInfo = new FileInfo(source);
            if (!sourceInfo.Exists || sourceInfo.Length <= 0)
            {
                return new SourceVerificationResult(false, errors);
            }

            if (!PathSafety.TryValidateDirectFilesystemPath(source, out var sourcePathError))
            {
                errors.Add($"{source}: source path is not direct: {sourcePathError}");
                return new SourceVerificationResult(false, errors);
            }

            // No same-size candidate means no byte-identical destination can
            // exist, so do not read/hash the source unnecessarily.
            if (!filesBySize.TryGetValue(sourceInfo.Length, out var candidates))
            {
                return new SourceVerificationResult(false, errors);
            }

            // Keep this source's proof order strict: the source prehash must complete
            // before any candidate is durable-checked.
            var sourceHash = await _hasher
                .Sha256Async(source, cancellationToken)
                .ConfigureAwait(false);
            foreach (var candidate in candidates)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (PathComparer.Instance.Equals(Path.GetFullPath(candidate), source))
                {
                    // A source file can never prove that an independent destination copy exists.
                    continue;
                }

                try
                {
                    // Pre-hash validation is memoized within this invocation only. Any
                    // replacement after this point is caught by the unmemoized re-validation
                    // after durable synchronization, before the candidate can prove reuse.
                    var preValidation = validationCache.Validate(candidate);
                    if (!preValidation.Valid)
                    {
                        errors.Add($"{candidate}: destination path is not direct: {preValidation.Error}");
                        continue;
                    }

                    // This cache is only a prefilter shared by source workers. A hash
                    // remembered from an earlier import can only rule a candidate out;
                    // any equal hash is re-read after durable synchronization below.
                    var destinationHash = (await destinationHashCache
                        .GetAsync(candidate, cancellationToken)
                        .ConfigureAwait(false)).Sha256;

                    if (!string.Equals(sourceHash, destinationHash, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    // The durability writer and post-sync reader use restrictive sharing.
                    // Serialize this proof only for the same candidate; unrelated paths can overlap.
                    var proofLock = candidateLocks.ForPath(candidate);
                    await proofLock.WaitAsync(cancellationToken).ConfigureAwait(false);
                    DurabilityResult durability;
                    string postDurabilityHash;
                    try
                    {
                        // A cache-readable SHA match is not sufficient for SD reuse.
                        // Synchronize the matched independent destination first.
                        durability = _durability.EnsureDurable(candidate);
                        if (!durability.Success)
                        {
                            errors.Add($"{candidate}: {durability.Error ?? "durable destination commit failed"}");
                            continue;
                        }

                        string? candidatePathError;
                        if (!PathSafety.TryValidateDirectFilesystemPath(candidate, out candidatePathError))
                        {
                            errors.Add($"{candidate}: destination path changed during durable verification: {candidatePathError}");
                            continue;
                        }

                        // Hash again *after* durable synchronization. Another process
                        // may have replaced or modified the candidate between the first
                        // hash handle closing and the durability handle opening. The
                        // earlier hash is therefore only a prefilter, never final proof.
                        postDurabilityHash = await _hasher
                            .Sha256Async(candidate, cancellationToken)
                            .ConfigureAwait(false);
                    }
                    finally
                    {
                        proofLock.Release();
                    }

                    if (!string.Equals(sourceHash, postDurabilityHash, StringComparison.Ordinal))
                    {
                        errors.Add($"{candidate}: destination bytes changed during durable verification.");
                        continue;
                    }

                    // Re-read the source after the destination durability proof.
                    // Without this step, media changed in place during the durable
                    // sync could be approved based on an obsolete source hash.
                    if (!PathSafety.TryValidateDirectFilesystemPath(source, out sourcePathError))
                    {
                        errors.Add($"{source}: source path changed during durable verification: {sourcePathError}");
                        continue;
                    }

                    var freshSourceHash = await _hasher
                        .Sha256Async(source, cancellationToken)
                        .ConfigureAwait(false);
                    if (!string.Equals(freshSourceHash, postDurabilityHash, StringComparison.Ordinal))
                    {
                        errors.Add($"{source}: source bytes changed during durable verification.");
                        continue;
                    }

                    return new SourceVerificationResult(
                        true, errors, durability.Level == DurabilityLevel.FlushOnly, freshSourceHash);
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    errors.Add($"{candidate}: {ex.Message}");
                }
            }

            return new SourceVerificationResult(false, errors);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            errors.Add($"{source}: {ex.Message}");
            return new SourceVerificationResult(false, errors);
        }
    }

    // Mirrors the root checks of DestinationFileIndexer with requireExistingRoot: true.
    // Verification can never approve reuse for a missing or aliased destination root.
    private static void ValidateDestinationRoot(string destinationRoot, List<string> errors)
    {
        if (string.IsNullOrWhiteSpace(destinationRoot))
        {
            errors.Add("Destination root does not exist or is not a directory.");
            return;
        }

        if (!PathSafety.TryValidateDirectFilesystemPath(destinationRoot, out var pathError))
        {
            errors.Add($"Destination root is not a direct filesystem path: {pathError}");
            return;
        }

        if (!Directory.Exists(destinationRoot))
        {
            errors.Add("Destination root does not exist or is not a directory.");
        }
    }

    // Copies the lookup-time buckets and adds this run's copy results. Every added
    // path is stat'ed for its real size; a file missing or unreadable here simply
    // never becomes a candidate, which can only fail closed. Buckets are copied so
    // the caller-owned index is never mutated.
    private static Dictionary<long, List<string>> MergeCopiedPaths(
        Dictionary<long, List<string>> filesBySize,
        IReadOnlyCollection<string>? additionalDestinationPaths)
    {
        var merged = filesBySize.ToDictionary(
            pair => pair.Key,
            pair => new List<string>(pair.Value));

        if (additionalDestinationPaths is null)
        {
            return merged;
        }

        foreach (var path in additionalDestinationPaths)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                continue;
            }

            FileInfo info;
            try
            {
                info = new FileInfo(path);
                if (!info.Exists || info.Length <= 0)
                {
                    continue;
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException)
            {
                continue;
            }

            var fullPath = Path.GetFullPath(path);
            if (!merged.TryGetValue(info.Length, out var bucket))
            {
                bucket = [];
                merged[info.Length] = bucket;
            }

            if (!bucket.Contains(fullPath, PathComparer.Instance))
            {
                bucket.Add(fullPath);
            }
        }

        return merged;
    }

    private sealed record SourceVerificationResult(
        bool Matched, IReadOnlyList<string> Errors, bool FlushOnly = false, string? SourceHash = null);
}
