using System.Text;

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
    // Unit separator: cannot appear inside a camera-relative path, so key fields
    // are unambiguous without escaping.
    private const char Separator = '\u001F';

    /// <summary>Deterministic ledger key: device key + normalized relative path + size + created/modified (seconds).</summary>
    public static string For(string deviceKey, CameraItem item)
    {
        ArgumentNullException.ThrowIfNull(deviceKey);
        ArgumentNullException.ThrowIfNull(item);

        var builder = new StringBuilder();
        builder.Append(deviceKey);
        builder.Append(Separator);
        builder.Append(NormalizeRelativePath(item.RelativePath));
        builder.Append(Separator);
        builder.Append(item.Size);
        builder.Append(Separator);
        builder.Append(FormatSeconds(item.Created));
        builder.Append(Separator);
        builder.Append(FormatSeconds(item.Modified));
        return builder.ToString();
    }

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

    private static string FormatSeconds(DateTimeOffset? timestamp)
    {
        if (timestamp is null) return "-";
        var utc = timestamp.Value.UtcDateTime;
        return new DateTime(utc.Ticks - (utc.Ticks % TimeSpan.TicksPerSecond), DateTimeKind.Utc)
            .ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture);
    }
}

/// <summary>In-memory set of camera items already proven imported. Persistence belongs to the App.</summary>
public sealed class CameraImportLedger
{
    private readonly HashSet<string> _keys;

    public CameraImportLedger(IEnumerable<string>? keys = null)
    {
        _keys = new HashSet<string>(StringComparer.Ordinal);
        if (keys is null) return;
        foreach (var key in keys)
        {
            Add(key);
        }
    }

    public IReadOnlyCollection<string> Keys => _keys;

    public bool Contains(string key) => !string.IsNullOrEmpty(key) && _keys.Contains(key);

    public void Add(string key)
    {
        if (string.IsNullOrEmpty(key)) return;
        _keys.Add(key);
    }
}

public sealed record CameraPlannedItem(CameraItem Item, string Key, string StagingPath, bool AlreadyStaged);

public sealed record CameraImportBatch(IReadOnlyList<CameraPlannedItem> Items, long TotalBytes);

public sealed record CameraImportPlan(
    IReadOnlyList<CameraImportBatch> Batches,
    int SkippedAlreadyImported,
    int SkippedUnsupported,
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
    /// Plans staged downloads for one camera device. Unsupported extensions and ledgered
    /// keys are excluded, zero/negative sizes are excluded with a warning. Survivors are
    /// sorted by capture time then path and split into batches of at most maxBatchBytes
    /// (a single item larger than the limit forms its own batch). StagingPath stays under
    /// stagingRoot with every dangerous component neutralized, collisions resolved by
    /// numeric suffixes, and length-mismatched pre-existing files avoided rather than reused.
    /// </summary>
    public CameraImportPlan Plan(
        string stagingRoot,
        string deviceKey,
        IReadOnlyList<CameraItem> items,
        CameraImportLedger ledger)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(stagingRoot);
        ArgumentException.ThrowIfNullOrWhiteSpace(deviceKey);
        ArgumentNullException.ThrowIfNull(items);
        ArgumentNullException.ThrowIfNull(ledger);

        var root = PathSafety.Normalize(stagingRoot);
        if (string.IsNullOrWhiteSpace(root))
        {
            throw new ArgumentException("Staging root could not be normalized.", nameof(stagingRoot));
        }

        var warnings = new List<string>();
        var skippedUnsupported = 0;
        var skippedAlreadyImported = 0;

        var survivors = new List<(CameraItem Item, string Key, string NormalizedPath)>();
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
                warnings.Add($"{item.RelativePath}: camera reported a non-positive size ({item.Size}); the item was excluded.");
                continue;
            }

            var key = CameraItemKey.For(deviceKey, item);
            if (ledger.Contains(key))
            {
                skippedAlreadyImported++;
                continue;
            }

            survivors.Add((item, key, CameraItemKey.NormalizeRelativePath(item.RelativePath)));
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

        foreach (var (item, key, normalizedPath) in survivors)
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
            var alreadyStaged = false;
            while (true)
            {
                var disk = InspectDiskEntry(candidate);
                var collidesInPlan = usedPaths.Contains(candidate);

                if (!collidesInPlan && disk == DiskEntryKind.Missing)
                {
                    alreadyStaged = false;
                    break;
                }

                if (!collidesInPlan && disk == DiskEntryKind.RegularFile)
                {
                    long length;
                    try
                    {
                        length = new FileInfo(candidate).Length;
                    }
                    catch
                    {
                        // Vanished or unreadable between inspection and measurement:
                        // never treat it as staged, never overwrite it.
                        length = -1;
                    }

                    if (length == item.Size)
                    {
                        alreadyStaged = true;
                        break;
                    }

                    warnings.Add(
                        $"{item.RelativePath}: existing staging file {candidate} has length {(length < 0 ? "unknown" : length.ToString(System.Globalization.CultureInfo.InvariantCulture))} instead of {item.Size};"
                        + " it is left untouched and a different staging name was assigned.");
                }
                else if (!collidesInPlan)
                {
                    warnings.Add(
                        $"{item.RelativePath}: staging path {candidate} is occupied by a non-regular file;"
                        + " it is left untouched and a different staging name was assigned.");
                }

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
            planned.Add(new CameraPlannedItem(item, key, candidate, alreadyStaged));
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

        return new CameraImportPlan(batches, skippedAlreadyImported, skippedUnsupported, warnings);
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

    private enum DiskEntryKind
    {
        Missing,
        RegularFile,
        Other
    }

    private static DiskEntryKind InspectDiskEntry(string path)
    {
        FileAttributes attributes;
        try
        {
            // On .NET 6+ the final component is inspected without following symlinks,
            // so a symlink reports ReparsePoint here even when its target is missing.
            attributes = File.GetAttributes(path);
        }
        catch (Exception ex) when (ex is FileNotFoundException or DirectoryNotFoundException)
        {
            return DiskEntryKind.Missing;
        }
        catch
        {
            // Uninspectable paths are never reused for staging.
            return DiskEntryKind.Other;
        }

        if ((attributes & FileAttributes.ReparsePoint) != 0) return DiskEntryKind.Other;
        if ((attributes & FileAttributes.Directory) != 0) return DiskEntryKind.Other;
        return DiskEntryKind.RegularFile;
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
