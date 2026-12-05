using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public sealed record AppPreferences(
    string DestinationPath,
    string[] RawExtensions)
{
    // CameraAutoImport / CameraEventName keys in existing settings.json files are
    // ignored on load (System.Text.Json skips unknown properties): camera auto-import
    // and the camera-only event name fallback were removed. Camera imports now use
    // the main window's event name, exactly like the SD card path.
    public static AppPreferences Default => new(
        Environment.GetFolderPath(Environment.SpecialFolder.MyPictures),
        MediaClassifier.DefaultRawExtensions.ToArray());
}

public interface IAppPreferencesStore
{
    /// <summary>
    /// Loads preferences. When the file existed but could not be read or parsed,
    /// <paramref name="corruptionWarning"/> carries a user-facing Japanese message
    /// and the original file has been quarantined instead of silently discarded.
    /// </summary>
    AppPreferences Load(out string? corruptionWarning);
    bool Save(AppPreferences preferences, out string? error);
}

public sealed class AppPreferencesStore : IAppPreferencesStore
{
    private readonly string _path;

    public AppPreferencesStore()
        : this(JsonSettingsFile.GetPath("settings.json"))
    {
    }

    public AppPreferencesStore(string path)
    {
        _path = path;
    }

    public AppPreferences Load(out string? corruptionWarning)
    {
        var loaded = JsonSettingsFile.Load(_path, AppPreferences.Default, out var corruption);
        corruptionWarning = corruption is null
            ? null
            : corruption.BackupPath is not null
                ? $"設定ファイルが壊れていたため初期値で起動しました (退避先: {corruption.BackupPath})"
                : $"設定ファイルが壊れていたため初期値で起動しました。壊れたファイルの退避に失敗しました ({corruption.Error})";
        var defaults = AppPreferences.Default;
        var destination = string.IsNullOrWhiteSpace(loaded.DestinationPath)
            ? defaults.DestinationPath
            : loaded.DestinationPath;
        var raw = loaded.RawExtensions is { Length: > 0 }
            ? loaded.RawExtensions
            : defaults.RawExtensions;
        return loaded with { DestinationPath = destination, RawExtensions = raw };
    }

    public bool Save(AppPreferences preferences, out string? error) =>
        JsonSettingsFile.Save(_path, preferences, out error);
}
