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
    /// <summary>Deterministic ledger key: device key + normalized relative path + size + created/modified (seconds).</summary>
    public static string For(string deviceKey, CameraItem item) => throw new NotImplementedException();

    /// <summary>First non-empty of serial ("sn:"), persistent id ("pid:"), name ("name:").</summary>
    public static string DeviceKey(string? serial, string? persistentId, string name) => throw new NotImplementedException();
}

/// <summary>In-memory set of camera items already proven imported. Persistence belongs to the App.</summary>
public sealed class CameraImportLedger
{
    public CameraImportLedger(IEnumerable<string>? keys = null) => throw new NotImplementedException();

    public IReadOnlyCollection<string> Keys => throw new NotImplementedException();

    public bool Contains(string key) => throw new NotImplementedException();

    public void Add(string key) => throw new NotImplementedException();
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

    public CameraImportPlanner(MediaClassifier classifier, long maxBatchBytes = DefaultMaxBatchBytes) =>
        throw new NotImplementedException();

    public CameraImportPlan Plan(
        string stagingRoot,
        string deviceKey,
        IReadOnlyList<CameraItem> items,
        CameraImportLedger ledger) => throw new NotImplementedException();
}
