namespace PhotoOrganizer.Core;

public sealed record MediaScanResult(IReadOnlyList<string> Files, IReadOnlyList<string> Errors)
{
    public bool IsComplete => Errors.Count == 0;
}

public sealed class MediaScanner
{
    // Folders macOS creates at a volume root for its own bookkeeping. They are
    // kernel-protected (EPERM even for the owner) and never hold camera output,
    // so they must not turn an otherwise complete card scan into a failure.
    // Only exact names directly under the scan root are skipped; any other
    // hidden directory stays in scope and still fails closed when unreadable.
    private static readonly HashSet<string> MacVolumeMetadataDirectories = new(StringComparer.OrdinalIgnoreCase)
    {
        ".Trashes",
        ".Spotlight-V100",
        ".fseventsd",
        ".TemporaryItems",
        ".DocumentRevisions-V100",
    };

    private readonly MediaClassifier _classifier;
    private readonly IStorageVolumeProvider? _volumeProvider;

    public MediaScanner(MediaClassifier classifier, IStorageVolumeProvider? volumeProvider = null)
    {
        _classifier = classifier;
        _volumeProvider = volumeProvider;
    }

    public MediaScanResult Scan(string root, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var files = new List<string>();
        var errors = new List<string>();

        if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
        {
            return new MediaScanResult([], ["Scan root does not exist or is not a directory."]);
        }

        var scanRoot = Path.GetFullPath(root);
        if (!PathSafety.TryValidateDirectFilesystemPath(scanRoot, out var pathError))
        {
            return new MediaScanResult([], [$"Scan root is not a direct filesystem path: {pathError}"]);
        }

        VolumeTraversalGuard guard;
        try
        {
            guard = VolumeTraversalGuard.Create(scanRoot, _volumeProvider);
        }
        catch (Exception ex)
        {
            return new MediaScanResult([], [$"Unable to establish scan volume boundary: {ex.Message}"]);
        }

        var stack = new Stack<string>();
        stack.Push(scanRoot);

        while (stack.Count > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var current = stack.Pop();
            FileSystemInfo[] entries;

            try
            {
                entries = new DirectoryInfo(current).EnumerateFileSystemInfos().ToArray();
            }
            catch (Exception ex)
            {
                errors.Add($"{current}: {ex.Message}");
                continue;
            }

            foreach (var entry in entries)
            {
                cancellationToken.ThrowIfCancellationRequested();

                try
                {
                    var attributes = entry.Attributes;
                    if ((attributes & FileAttributes.ReparsePoint) != 0)
                    {
                        continue;
                    }

                    if ((attributes & FileAttributes.Directory) != 0)
                    {
                        if (guard.IsNestedMountedVolume(entry.FullName))
                        {
                            continue;
                        }

                        if (ReferenceEquals(current, scanRoot) && MacVolumeMetadataDirectories.Contains(entry.Name))
                        {
                            continue;
                        }

                        stack.Push(entry.FullName);
                        continue;
                    }

                    if (entry is not FileInfo file || !_classifier.IsSupported(file.FullName))
                    {
                        continue;
                    }

                    files.Add(file.FullName);
                    if (file.Length <= 0)
                    {
                        errors.Add($"{file.FullName}: supported media is zero bytes.");
                    }
                }
                catch (Exception ex)
                {
                    errors.Add($"{entry.FullName}: {ex.Message}");
                }
            }
        }

        files.Sort(PathComparer.Instance);
        return new MediaScanResult(files, errors);
    }
}
