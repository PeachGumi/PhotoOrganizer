namespace PhotoOrganizer.Core;

public sealed class ImportCoordinator
{
    private static readonly int MaxConcurrentIoOperations = Math.Clamp(
        Environment.ProcessorCount,
        1,
        4);

    private readonly MediaClassifier _classifier;
    private readonly MediaScanner _scanner;
    private readonly SafeCopyService _copyService;
    private readonly FormatSafetyVerifier _verifier;
    private readonly DestinationLibrary _destinationLibrary;
    private readonly MediaDateResolver _dateResolver;
    private readonly StorageSessionTracker _storageSessions;
    private readonly CameraCardRootResolver _cardRoots;

    public ImportCoordinator(
        MediaClassifier classifier,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots,
        IStorageVolumeProvider volumeProvider,
        IFileDurabilityService? durabilityService = null,
        DestinationHashStore? destinationHashStore = null)
        : this(classifier, storageSessions, cardRoots, volumeProvider, durabilityService, destinationHashStore, null)
    {
    }

    internal ImportCoordinator(
        MediaClassifier classifier,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots,
        IStorageVolumeProvider volumeProvider,
        IFileDurabilityService? durabilityService,
        DestinationHashStore? destinationHashStore,
        IFileHasher? verificationHasher)
    {
        _classifier = classifier;
        _scanner = new MediaScanner(classifier, volumeProvider);
        _copyService = new SafeCopyService(durabilityService, destinationHashStore);
        _verifier = new FormatSafetyVerifier(
            classifier,
            volumeProvider,
            hasher: verificationHasher,
            durability: durabilityService,
            maxDegreeOfParallelism: MaxConcurrentIoOperations,
            hashStore: destinationHashStore);
        _destinationLibrary = new DestinationLibrary(
            volumeProvider,
            maxDegreeOfParallelism: MaxConcurrentIoOperations,
            hashStore: destinationHashStore);
        _dateResolver = new MediaDateResolver();
        _storageSessions = storageSessions;
        _cardRoots = cardRoots;
    }

    public ScanSessionResult ScanCard(
        string selectedPath,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var root = _cardRoots.Resolve(selectedPath);
        if (root is null)
        {
            return BlockedScan(
                "A complete camera-card root containing DCIM or PRIVATE could not be established.",
                ScanFailureReason.InvalidCardRoot);
        }

        var identity = _storageSessions.Capture(root);
        if (identity is null)
        {
            return BlockedScan(
                "The camera-card mount-session identity is unavailable.",
                ScanFailureReason.MissingMountSessionIdentity);
        }

        if (string.IsNullOrWhiteSpace(identity.PhysicalDeviceFingerprint))
        {
            return BlockedScan(
                "The camera-card physical-device identity is unavailable.",
                ScanFailureReason.MissingPhysicalDeviceIdentity);
        }

        var scan = _scanner.Scan(root, cancellationToken);
        if (!_storageSessions.Matches(identity, root))
        {
            return BlockedScan(
                "The camera-card volume changed while it was being scanned.",
                ScanFailureReason.StorageChanged);
        }

        if (!scan.IsComplete)
        {
            return BlockedScan(
                "The camera card could not be scanned completely.",
                ScanFailureReason.IncompleteScan,
                scan.Errors);
        }

        if (scan.Files.Count == 0)
        {
            return BlockedScan(
                "No supported media exists on the selected camera card.",
                ScanFailureReason.NoSupportedMedia);
        }

        return new ScanSessionResult(
            ImportSafetyStatus.Ready,
            new ImportScanSession(root, identity, scan.Files),
            $"Complete scan: {scan.Files.Count} supported file(s).",
            []);
    }

    /// <summary>
    /// Scans the application-owned local staging folder that holds files downloaded from a
    /// directly connected camera. Does not go through CameraCardRootResolver.
    /// </summary>
    public ScanSessionResult ScanStagedCameraFolder(
        string stagingRoot,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        string root;
        try
        {
            root = PathSafety.Normalize(stagingRoot);
        }
        catch
        {
            root = string.Empty;
        }

        if (string.IsNullOrWhiteSpace(root)
            || !Directory.Exists(root)
            || !PathSafety.TryValidateDirectFilesystemPath(root, out _))
        {
            return BlockedScan(
                "The camera staging folder is unavailable or is not a direct filesystem path.",
                ScanFailureReason.InvalidCardRoot);
        }

        var identity = _storageSessions.Capture(root);
        if (identity is null)
        {
            return BlockedScan(
                "The camera staging mount-session identity is unavailable.",
                ScanFailureReason.MissingMountSessionIdentity);
        }

        // Unlike a removable camera card, the staging folder lives on a volume the app
        // already trusts, so a missing physical-device fingerprint is not a blocker here.

        var scan = _scanner.Scan(root, cancellationToken);
        if (!_storageSessions.Matches(identity, root))
        {
            return BlockedScan(
                "The camera staging volume changed while it was being scanned.",
                ScanFailureReason.StorageChanged);
        }

        if (!scan.IsComplete)
        {
            return BlockedScan(
                "The camera staging folder could not be scanned completely.",
                ScanFailureReason.IncompleteScan,
                scan.Errors);
        }

        if (scan.Files.Count == 0)
        {
            return BlockedScan(
                "No supported media exists in the camera staging folder.",
                ScanFailureReason.NoSupportedMedia);
        }

        return new ScanSessionResult(
            ImportSafetyStatus.Ready,
            new ImportScanSession(root, identity, scan.Files) { IsAppStaging = true },
            $"Complete scan: {scan.Files.Count} supported file(s).",
            []);
    }

    /// <param name="eventDateKeyOverride">
    /// When non-null, a strict "yyyy-MM-dd" key that replaces the per-run capture-date
    /// resolution as the event folder date. A camera import transfers in batches, each
    /// of which is a separate ImportAsync run; without pinning, every batch would derive
    /// its own earliest date and one import could split across multiple event folders.
    /// </param>
    public async Task<ImportRunResult> ImportAsync(
        ImportScanSession session,
        string destinationRoot,
        string eventName,
        IProgress<ImportProgress>? progress = null,
        CancellationToken cancellationToken = default,
        string? eventDateKeyOverride = null)
    {
        var warnings = new List<string>();
        var errors = new List<string>();
        var summary = new ImportSummary(session.Files.Count, 0, 0, session.Files.Count, string.Empty, warnings, errors);

        try
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (!session.IsAppStaging
                && string.IsNullOrWhiteSpace(session.SourceIdentity.PhysicalDeviceFingerprint))
            {
                return Blocked("The camera-card physical-device identity is unavailable. Scan it again before importing.", summary);
            }

            if (!_storageSessions.Matches(session.SourceIdentity, session.CardRoot))
            {
                return Blocked("The camera card changed after the successful scan. Scan it again.", summary);
            }

            if (string.IsNullOrWhiteSpace(destinationRoot))
            {
                return Blocked("Destination is empty.", summary);
            }

            if (string.IsNullOrWhiteSpace(eventName))
            {
                return Blocked("Event name is empty.", summary);
            }

            string? pinnedDateKey = null;
            if (eventDateKeyOverride is not null)
            {
                // The key becomes a path component, so nothing but the exact canonical
                // shape is accepted; the check runs before any scanning or copying.
                if (!DateTime.TryParseExact(
                        eventDateKeyOverride,
                        "yyyy-MM-dd",
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None,
                        out var pinnedDate)
                    || pinnedDate.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) != eventDateKeyOverride)
                {
                    return Blocked("The event date key override is not a valid yyyy-MM-dd key.", summary);
                }

                pinnedDateKey = eventDateKeyOverride;
            }

            var destination = PathSafety.Normalize(destinationRoot);
            if (PathSafety.IsSameOrDescendant(destination, session.CardRoot, _storageSessions.PathComparison)
                || PathSafety.IsSameOrDescendant(session.CardRoot, destination, _storageSessions.PathComparison))
            {
                return Blocked("Destination must not be the camera card or its parent/child path.", summary);
            }

            var destinationIdentity = _storageSessions.Capture(destination);
            if (destinationIdentity is null)
            {
                return Blocked("Destination mount-session identity is unavailable.", summary);
            }

            if (string.IsNullOrWhiteSpace(destinationIdentity.PhysicalDeviceFingerprint))
            {
                return Blocked("Destination physical-device identity is unavailable. Choose a destination whose physical storage can be verified.", summary);
            }

            if (!session.IsAppStaging
                && (destinationIdentity.SessionId == session.SourceIdentity.SessionId
                    || string.Equals(destinationIdentity.Fingerprint, session.SourceIdentity.Fingerprint, StringComparison.Ordinal)))
            {
                return Blocked("Destination must be on a different volume from the camera card.", summary);
            }

            if (!session.IsAppStaging
                && string.Equals(
                    destinationIdentity.PhysicalDeviceFingerprint,
                    session.SourceIdentity.PhysicalDeviceFingerprint,
                    StringComparison.Ordinal))
            {
                return Blocked("Destination must be on a different physical storage device from the camera card.", summary);
            }

            var initialFiles = session.Files
                .Where(_classifier.IsSupported)
                .Select(Path.GetFullPath)
                .ToHashSet(PathComparer.Instance);

            if (initialFiles.Count == 0)
            {
                return Blocked("The scan session contains no supported media.", summary);
            }

            foreach (var source in initialFiles)
            {
                if (!PathSafety.IsSameOrDescendant(source, session.CardRoot, _storageSessions.PathComparison)
                    || !PathSafety.TryValidateDirectFilesystemPath(source, out _))
                {
                    return Blocked(
                        "The scan session contains media outside the direct camera-card filesystem path. Scan the card again.",
                        summary);
                }
            }

            // A network destination library can take minutes to index. Report the scanned
            // entry count so the import does not sit silently in its pre-copy phase.
            IProgress<long>? indexProgress = progress is null
                ? null
                : new Progress<long>(entries => progress.Report(new ImportProgress(
                    ImportProgressPhase.CheckingDestination,
                    (int)Math.Min(entries, int.MaxValue),
                    0,
                    $"Destination library entries scanned: {entries}")));

            var lookup = await _destinationLibrary
                .FindVerifiedBackupsAsync(initialFiles, destination, cancellationToken, indexProgress)
                .ConfigureAwait(false);

            if (lookup.Errors.Count > 0)
            {
                warnings.Add($"Destination library lookup reported {lookup.Errors.Count} error(s). Final reuse verification remains fail-closed.");
            }

            var pending = initialFiles
                .Where(path => !lookup.MatchedSources.Contains(path))
                .OrderBy(path => path, PathComparer.Instance)
                .ToArray();

            var skipped = initialFiles.Count - pending.Length;
            if (skipped > 0)
            {
                warnings.Add($"Skipped {skipped} file(s) already proven byte-identical in the destination library.");
            }

            string dateKey;
            if (pinnedDateKey is not null)
            {
                // A multi-batch camera import pins the key of its first batch so every
                // batch of the same import shares one event folder.
                dateKey = pinnedDateKey;
            }
            else
            {
                IEnumerable<string> dateFiles = pending.Length == 0 ? initialFiles : pending;
                var dateResolution = _dateResolver.ResolveDateSummary(dateFiles);
                dateKey = dateResolution.EarliestDateKey;
                var dateKeys = dateResolution.DateKeys;
                if (dateKeys.Count > 1)
                {
                    warnings.Add($"Multiple capture dates detected ({string.Join(", ", dateKeys)}); using earliest date {dateKey}.");
                }
            }

            var sanitizedEvent = SanitizeEventName(eventName);
            if (string.IsNullOrWhiteSpace(sanitizedEvent))
            {
                return Blocked("Event name contains no usable filename characters.", summary);
            }

            var basePath = pending.Length == 0
                ? destination
                : Path.Combine(destination, dateKey[..4], $"{dateKey}_{sanitizedEvent}");
            summary = summary with
            {
                Failed = 0,
                SkippedAlreadyBackedUp = skipped,
                BasePath = basePath
            };

            if (pending.Length > 0)
            {
                var requiredBytes = pending.Sum(path => new FileInfo(path).Length);
                var availableBytes = TryGetAvailableBytes(destinationIdentity.RootPath);
                if (availableBytes is not null && availableBytes.Value < requiredBytes)
                {
                    return Blocked(
                        $"Destination free space is insufficient. Required {requiredBytes} bytes; available {availableBytes.Value} bytes.",
                        summary with { Failed = pending.Length });
                }

            }

            var copied = 0;
            var failed = 0;
            // Destination paths proven by this run's copies. Final verification
            // merges them into the lookup-time index instead of rescanning the
            // library; every match is still re-proven by a post-durability read.
            var copiedDestinationPaths = new List<string>();
            void ApplyCopyResults(IEnumerable<PendingCopyResult> completed)
            {
                foreach (var completedCopy in completed)
                {
                    if (completedCopy.Result.Status == CopyStatus.Failed)
                    {
                        failed++;
                        errors.Add($"{completedCopy.Source}: {completedCopy.Result.Error ?? "copy failed"}");
                    }
                    else if (completedCopy.Result.Status == CopyStatus.Copied)
                    {
                        copied++;
                        if (completedCopy.Result.DestinationPath is not null)
                        {
                            copiedDestinationPaths.Add(completedCopy.Result.DestinationPath);
                        }
                    }
                    else
                    {
                        skipped++;
                        if (completedCopy.Result.DestinationPath is not null)
                        {
                            copiedDestinationPaths.Add(completedCopy.Result.DestinationPath);
                        }
                    }
                }
            }

            using var destinationGate = new DestinationPathGate();
            for (var batchStart = 0; batchStart < pending.Length; batchStart += MaxConcurrentIoOperations)
            {
                var batchEnd = Math.Min(batchStart + MaxConcurrentIoOperations, pending.Length);
                var batch = new List<Task<PendingCopyResult>>(batchEnd - batchStart);
                var batchDrained = false;

                try
                {
                    progress?.Report(new ImportProgress(
                        ImportProgressPhase.Copying,
                        batchStart,
                        pending.Length,
                        $"Copying {batchStart}/{pending.Length}"));

                    for (var index = batchStart; index < batchEnd; index++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();

                        if (!StorageMatches(session, destinationIdentity, destination))
                        {
                            ApplyCopyResults(await Task.WhenAll(batch).ConfigureAwait(false));
                            batchDrained = true;
                            return Blocked(
                                "Source or destination storage changed during copying.",
                                summary with
                                {
                                    Copied = copied,
                                    SkippedAlreadyBackedUp = skipped,
                                    Failed = failed + pending.Length - index
                                });
                        }

                        var source = pending[index];
                        var kind = _classifier.Classify(source);
                        if (kind is null)
                        {
                            failed++;
                            errors.Add($"{source}: file became unsupported unexpectedly.");
                            continue;
                        }

                        batch.Add(CopyPendingAsync(
                            source,
                            Path.Combine(basePath, MediaClassifier.FolderName(kind.Value)),
                            destinationGate,
                            cancellationToken));
                    }

                    ApplyCopyResults(await Task.WhenAll(batch).ConfigureAwait(false));
                    batchDrained = true;
                    progress?.Report(new ImportProgress(
                        ImportProgressPhase.Copying,
                        batchEnd,
                        pending.Length,
                        $"Copying {batchEnd}/{pending.Length}"));
                }
                finally
                {
                    if (!batchDrained && batch.Count > 0)
                    {
                        try
                        {
                            // Keep ImportAsync alive until every copy already handed
                            // to the batch has completed, even when the loop exits
                            // through cancellation or an unexpected exception.
                            await Task.WhenAll(batch).ConfigureAwait(false);
                        }
                        catch
                        {
                            // Preserve the original failure; awaiting WhenAll above
                            // still observes every started task.
                        }
                    }
                }
            }

            summary = summary with
            {
                Copied = copied,
                SkippedAlreadyBackedUp = skipped,
                Failed = failed
            };

            progress?.Report(new ImportProgress(
                ImportProgressPhase.Copying,
                pending.Length,
                pending.Length,
                "Copy processing complete; camera-card reuse is not approved yet."));

            if (failed > 0)
            {
                return Blocked("One or more supported media files failed to copy. Do not reuse the card.", summary);
            }

            if (!StorageMatches(session, destinationIdentity, destination))
            {
                return Blocked("Source or destination storage changed after copying.", summary);
            }

            progress?.Report(new ImportProgress(
                ImportProgressPhase.Rescanning,
                0,
                initialFiles.Count,
                "Rescanning the complete camera card."));

            var rescan = _scanner.Scan(session.CardRoot, cancellationToken);

            if (!StorageMatches(session, destinationIdentity, destination))
            {
                return Blocked("Source or destination storage changed during the post-import rescan.", summary);
            }

            if (!rescan.IsComplete)
            {
                errors.AddRange(rescan.Errors);
                return Blocked("Post-import camera-card scan was incomplete. Do not reuse the card.", summary);
            }

            if (rescan.Files.Count == 0)
            {
                return Blocked("No supported media was visible during the post-import rescan.", summary);
            }

            var rescanned = rescan.Files.Select(Path.GetFullPath).ToHashSet(PathComparer.Instance);
            if (!initialFiles.IsSubsetOf(rescanned))
            {
                return Blocked("Supported media visible before import is missing from the post-import rescan.", summary);
            }

            progress?.Report(new ImportProgress(
                ImportProgressPhase.Verifying,
                0,
                rescan.Files.Count,
                "Verifying destination SHA-256 and durable storage commit."));

            var verifiedSourceHashes = new Dictionary<string, string>(PathComparer.Instance);
            var verification = await _verifier
                .VerifyAsync(rescan.Files, destination, cancellationToken, lookup.FileIndex, copiedDestinationPaths, verifiedSourceHashes)
                .ConfigureAwait(false);

            if (!StorageMatches(session, destinationIdentity, destination))
            {
                return Blocked("Source or destination storage changed during final byte and durability verification.", summary, verification);
            }

            if (!verification.IsSafe)
            {
                errors.AddRange(verification.Errors);
                return Blocked(
                    $"Only {verification.Verified} of {verification.Total} supported file(s) were verified and durably synchronized in the destination. Do not reuse the card.",
                    summary,
                    verification);
            }

            // Recheck the whole-card file set after destination verification, then
            // re-read only the source bytes to catch changes at the same paths.
            var finalRescan = _scanner.Scan(session.CardRoot, cancellationToken);

            if (!StorageMatches(session, destinationIdentity, destination))
            {
                return Blocked(
                    "Source or destination storage changed during the final camera-card consistency scan.",
                    summary,
                    verification);
            }

            if (!finalRescan.IsComplete)
            {
                errors.AddRange(finalRescan.Errors);
                return Blocked(
                    "Final camera-card consistency scan was incomplete. Do not reuse the card.",
                    summary,
                    verification);
            }

            var finalFiles = finalRescan.Files
                .Select(Path.GetFullPath)
                .ToHashSet(PathComparer.Instance);
            if (!rescanned.SetEquals(finalFiles))
            {
                return Blocked(
                    "Supported media changed during final verification. Do not reuse the card.",
                    summary,
                    verification);
            }

            progress?.Report(new ImportProgress(
                ImportProgressPhase.Verifying,
                verification.Verified,
                verification.Total,
                "Destination copies verified and durably synchronized; checking final source bytes."));

            var sourceRecheckError = await _verifier
                .RecheckSourceHashesAsync(finalFiles, verifiedSourceHashes, cancellationToken)
                .ConfigureAwait(false);
            if (sourceRecheckError is not null)
            {
                errors.Add(sourceRecheckError);
                return Blocked($"Final source verification failed: {sourceRecheckError} Do not reuse the card.", summary, verification);
            }

            if (!StorageMatches(session, destinationIdentity, destination))
            {
                return Blocked("Source or destination storage changed during the final source byte recheck.", summary, verification);
            }

            if (verification.FullSyncUnsupported)
            {
                warnings.Add(
                    "保存先が完全同期（F_FULLFSYNC）非対応のため、fsync までの書き出しで確定しました。"
                    + "デバイスへの書き込み完了保証は保存先ストレージに依存します。");
            }

            cancellationToken.ThrowIfCancellationRequested();
            return new ImportRunResult(
                ImportSafetyStatus.SafeToReuse,
                $"Verified {verification.Verified} supported file(s) by size and SHA-256 and durably synchronized destination storage. Camera card may be reused.",
                summary,
                verification)
            {
                // Only a run that had new copy candidates reports the key it used, so
                // a batched camera import can pin its folder date to the first batch
                // that really copied new media instead of a duplicates-only batch.
                EventDateKey = pending.Length > 0 ? dateKey : null
            };
        }
        catch (OperationCanceledException)
        {
            return Blocked("Import was cancelled before final verification. Do not reuse the card.", summary);
        }
        catch (Exception ex)
        {
            errors.Add(ex.Message);
            return Blocked("Import failed before final verification. Do not reuse the card.", summary);
        }
    }

    public static string SanitizeEventName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars()
            .Concat(['/', '\\', ':', '*', '?', '"', '<', '>', '|'])
            .ToHashSet();
        var sanitized = new string(name.Select(ch => invalid.Contains(ch) || char.IsControl(ch) ? '_' : ch).ToArray());
        var trimmed = sanitized.Trim();
        var length = trimmed.Length;
        while (length > 0 && (trimmed[length - 1] == '.' || char.IsWhiteSpace(trimmed[length - 1])))
        {
            length--;
        }
        return trimmed[..length];
    }

    private bool StorageMatches(
        ImportScanSession session,
        StorageSessionIdentity destinationIdentity,
        string destination) =>
        _storageSessions.MatchesPair(
            session.SourceIdentity,
            session.CardRoot,
            destinationIdentity,
            destination);

    private async Task<PendingCopyResult> CopyPendingAsync(
        string source,
        string destinationDirectory,
        DestinationPathGate destinationGate,
        CancellationToken cancellationToken)
    {
        var result = await _copyService
            .CopyAsync(source, destinationDirectory, destinationGate, cancellationToken)
            .ConfigureAwait(false);
        return new PendingCopyResult(source, result);
    }

    private sealed record PendingCopyResult(string Source, CopyResult Result);

    private static long? TryGetAvailableBytes(string volumeRoot)
    {
        try
        {
            return new DriveInfo(volumeRoot).AvailableFreeSpace;
        }
        catch
        {
            return null;
        }
    }

    private static ScanSessionResult BlockedScan(
        string message,
        ScanFailureReason failureReason,
        IReadOnlyList<string>? errors = null) =>
        new(ImportSafetyStatus.Blocked, null, message, errors ?? [])
        {
            FailureReason = failureReason
        };

    private static ImportRunResult Blocked(
        string message,
        ImportSummary summary,
        FormatVerificationResult? verification = null) =>
        new(ImportSafetyStatus.Blocked, message, summary, verification);
}
