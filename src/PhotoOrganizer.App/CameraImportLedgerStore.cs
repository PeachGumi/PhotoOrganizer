namespace PhotoOrganizer.App;

/// <summary>
/// Persists the camera import ledger (camera-import-ledger.json) through JsonSettingsFile.
/// Only items whose batch reached the final SafeToReuse verification may be recorded here.
/// </summary>
public sealed class CameraImportLedgerStore
{
    private readonly string _path;

    private sealed record LedgerFile(string[] Keys);

    public CameraImportLedgerStore()
        : this(JsonSettingsFile.GetPath("camera-import-ledger.json"))
    {
    }

    public CameraImportLedgerStore(string path)
    {
        _path = path;
    }

    /// <summary>Loads the recorded keys. A missing or unreadable file yields an empty set.</summary>
    public IReadOnlyCollection<string> Load()
    {
        var file = JsonSettingsFile.Load<LedgerFile?>(_path, null);
        if (file?.Keys is null) return [];
        return new HashSet<string>(file.Keys, StringComparer.Ordinal);
    }

    public bool Save(IEnumerable<string> keys, out string? error) =>
        JsonSettingsFile.Save(_path, new LedgerFile(keys.ToArray()), out error);
}
