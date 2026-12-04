namespace PhotoOrganizer.Core;

/// <summary>
/// One file reported by a directly connected (PTP/MTP) camera. ItemId is only valid
/// within the helper session that produced the catalog.
/// </summary>
public sealed record CameraItem(
    string ItemId,
    string RelativePath,
    string Name,
    long Size,
    DateTimeOffset? Created,
    DateTimeOffset? Modified);

public static class CameraItemKey
{
    /// <summary>First non-empty of serial ("sn:"), persistent id ("pid:"), name ("name:").</summary>
    public static string DeviceKey(string? serial, string? persistentId, string name)
    {
        if (!string.IsNullOrWhiteSpace(serial)) return $"sn:{serial}";
        if (!string.IsNullOrWhiteSpace(persistentId)) return $"pid:{persistentId}";
        return $"name:{name}";
    }

    internal static string NormalizeRelativePath(string relativePath)
    {
        var normalized = (relativePath ?? string.Empty).Replace('\\', '/');
        return normalized.TrimStart('/');
    }
}

public sealed record CameraPlannedItem(CameraItem Item, string StagingPath);

public sealed record CameraImportBatch(IReadOnlyList<CameraPlannedItem> Items, long TotalBytes);

public sealed record CameraImportPlan(
    IReadOnlyList<CameraImportBatch> Batches,
    int SkippedUnsupported,
    int SkippedUnusable,
    IReadOnlyList<string> Warnings);

public sealed class CameraImportPlanner
{
    public const long DefaultMaxBatchBytes = 8L * 1024 * 1024 * 1024;

    private static readonly HashSet<char> InvalidComponentChars = BuildInvalidComponentChars();

    private readonly MediaClassifier _classifier;
    private readonly long _maxBatchBytes;

    public CameraImportPlanner(MediaClassifier classifier, long maxBatchBytes = DefaultMaxBatchBytes)
    {
        _classifier = classifier ?? throw new ArgumentNullException(nameof(classifier));
        if (maxBatchBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maxBatchBytes));
        _maxBatchBytes = maxBatchBytes;
    }

    /// <summary>
    /// Plans staged downloads for one batch of one camera device. Unsupported extensions are
    /// counted as out-of-scope, zero/negative sizes as unusable; neither is ever transferred.
    /// Survivors are sorted by capture time then path and split into batches of at most
    /// maxBatchBytes (a single item larger than the limit forms its own batch).
    /// The staging root is always a fresh, dedicated per-batch directory owned by the caller,
    /// so planning never inspects the disk: there is no ledger-based skipping and no reuse of
    /// pre-existing same-name/same-size files, neither of which can prove content identity
    /// without an original hash. In-plan name collisions are resolved by numeric suffixes.
    /// </summary>
    public CameraImportPlan Plan(
        string stagingRoot,
        IReadOnlyList<CameraItem> items)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(stagingRoot);
        ArgumentNullException.ThrowIfNull(items);

        var root = PathSafety.Normalize(stagingRoot);
        if (string.IsNullOrWhiteSpace(root))
        {
            throw new ArgumentException("Staging root could not be normalized.", nameof(stagingRoot));
        }

        var warnings = new List<string>();
        var skippedUnsupported = 0;
        var skippedUnusable = 0;

        var survivors = new List<(CameraItem Item, string NormalizedPath)>();
        foreach (var item in items)
        {
            if (item is null) continue;

            if (!_classifier.IsSupported(item.Name))
            {
                skippedUnsupported++;
                continue;
            }

            if (item.Size <= 0)
            {
                skippedUnusable++;
                warnings.Add($"{item.RelativePath}: camera reported a non-positive size ({item.Size}); the item was excluded.");
                continue;
            }

            survivors.Add((item, CameraItemKey.NormalizeRelativePath(item.RelativePath)));
        }

        // Capture time first (items with no timestamp sort last), then relative path.
        // Ordinal keeps the ordering deterministic across machines and locales.
        survivors.Sort((left, right) =>
        {
            var leftTime = left.Item.Created ?? left.Item.Modified;
            var rightTime = right.Item.Created ?? right.Item.Modified;
            var byTime = (leftTime, rightTime) switch
            {
                (null, null) => 0,
                (null, _) => 1,
                (_, null) => -1,
                _ => leftTime!.Value.CompareTo(rightTime!.Value)
            };
            if (byTime != 0) return byTime;
            return string.Compare(left.NormalizedPath, right.NormalizedPath, StringComparison.Ordinal);
        });

        var usedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var planned = new List<CameraPlannedItem>(survivors.Count);

        foreach (var (item, normalizedPath) in survivors)
        {
            var basePath = BuildStagingPath(root, normalizedPath);
            if (!PathSafety.IsSameOrDescendant(basePath, root, StringComparison.Ordinal))
            {
                // Sanitization makes this unreachable; stay fail-closed if a platform
                // path rule ever changes underneath us.
                warnings.Add($"{item.RelativePath}: sanitized staging path escaped the staging root; the item was excluded.");
                continue;
            }

            var candidate = basePath;
            var suffix = 1;
            while (usedPaths.Contains(candidate))
            {
                suffix++;
                candidate = WithNumericSuffix(basePath, suffix);
                if (!PathSafety.IsSameOrDescendant(candidate, root, StringComparison.Ordinal))
                {
                    warnings.Add($"{item.RelativePath}: suffixed staging path escaped the staging root; the item was excluded.");
                    candidate = null!;
                    break;
                }
            }

            if (candidate is null) continue;

            usedPaths.Add(candidate);
            planned.Add(new CameraPlannedItem(item, candidate));
        }

        var batches = new List<CameraImportBatch>();
        var currentItems = new List<CameraPlannedItem>();
        var currentBytes = 0L;
        foreach (var plannedItem in planned)
        {
            if (currentItems.Count > 0 && currentBytes + plannedItem.Item.Size > _maxBatchBytes)
            {
                batches.Add(new CameraImportBatch(currentItems.ToArray(), currentBytes));
                currentItems = new List<CameraPlannedItem>();
                currentBytes = 0;
            }

            currentItems.Add(plannedItem);
            currentBytes += plannedItem.Item.Size;
        }

        if (currentItems.Count > 0)
        {
            batches.Add(new CameraImportBatch(currentItems.ToArray(), currentBytes));
        }

        return new CameraImportPlan(batches, skippedUnsupported, skippedUnusable, warnings);
    }

    private static string BuildStagingPath(string root, string normalizedRelativePath)
    {
        var components = normalizedRelativePath
            .Split('/', StringSplitOptions.None)
            .Select(SanitizeComponent)
            .ToArray();
        return Path.Combine(new[] { root }.Concat(components).ToArray());
    }

    private static string SanitizeComponent(string component)
    {
        if (string.IsNullOrEmpty(component) || component is "." or "..") return "_";

        var chars = component
            .Select(ch => char.IsControl(ch) || InvalidComponentChars.Contains(ch) ? '_' : ch)
            .ToArray();
        var sanitized = new string(chars);
        if (sanitized is "." or "..") return "_";
        if (string.IsNullOrEmpty(sanitized)) return "_";

        // Never produce a hidden component; in particular a camera-controlled name must
        // not collide with the app's own ".camera-partial-" transfer convention.
        if (sanitized.StartsWith('.')) sanitized = "_" + sanitized;
        return sanitized;
    }

    private static string WithNumericSuffix(string basePath, int suffix)
    {
        var directory = Path.GetDirectoryName(basePath) ?? string.Empty;
        var name = Path.GetFileNameWithoutExtension(basePath);
        var extension = Path.GetExtension(basePath);
        return Path.Combine(directory, $"{name}_{suffix}{extension}");
    }

    private static HashSet<char> BuildInvalidComponentChars()
    {
        var chars = new HashSet<char>(Path.GetInvalidFileNameChars());
        // Windows-reserved characters are banned everywhere so a catalog captured on
        // one platform cannot produce unsafe paths on another.
        foreach (var ch in new[] { '/', '\\', ':', '*', '?', '"', '<', '>', '|' })
        {
            chars.Add(ch);
        }

        return chars;
    }
}
