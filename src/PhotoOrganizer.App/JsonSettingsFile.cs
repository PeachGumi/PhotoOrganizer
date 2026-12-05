using System.Text.Json;

namespace PhotoOrganizer.App;

internal static class JsonSettingsFile
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    public static string GetPath(string fileName) => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "PhotoOrganizer",
        fileName);

    public static T Load<T>(string path, T fallback) =>
        Load(path, fallback, out _);

    public static T Load<T>(string path, T fallback, out JsonSettingsCorruption? corruption)
    {
        corruption = null;
        string contents;
        try
        {
            if (!File.Exists(path)) return fallback;
            contents = File.ReadAllText(path);
        }
        catch
        {
            // An unreadable settings file is corrupt for practical purposes:
            // keep it as evidence and fall back instead of crashing startup.
            corruption = QuarantineCorruptFile(path, "ファイルを読み取れませんでした");
            return fallback;
        }

        try
        {
            var loaded = JsonSerializer.Deserialize<T>(contents);
            return loaded is null ? fallback : loaded;
        }
        catch (Exception exception) when (exception is JsonException or NotSupportedException)
        {
            // A parse failure must never silently drop the original file: the next
            // successful save atomically overwrites it and the user's original
            // destination path evidence would be gone.
            corruption = QuarantineCorruptFile(path, exception.Message);
            return fallback;
        }
    }

    /// <summary>
    /// Moves the unreadable/unparseable settings file aside as
    /// <c>&lt;name&gt;.corrupt-&lt;utc&gt;</c> so a later save cannot overwrite the
    /// original contents. BackupPath is null when the quarantine move itself fails.
    /// </summary>
    private static JsonSettingsCorruption? QuarantineCorruptFile(string path, string error)
    {
        try
        {
            // ':' is not allowed in Windows file names, so the UTC stamp uses dashes.
            var backup = $"{path}.corrupt-{DateTime.UtcNow:yyyy-MM-ddTHH-mm-ssZ}";
            if (File.Exists(backup))
            {
                backup = $"{backup}.{Guid.NewGuid():N}";
            }

            File.Move(path, backup);
            return new JsonSettingsCorruption(path, backup, error);
        }
        catch
        {
            // Quarantine failure must not block startup; the fallback still applies.
            return new JsonSettingsCorruption(path, BackupPath: null, error);
        }
    }

    public static bool Save<T>(string path, T value, out string? error)
    {
        var temporary = path + ".tmp-" + Guid.NewGuid().ToString("N");
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(temporary, JsonSerializer.Serialize(value, JsonOptions));
            ReplaceAtomically(temporary, path);
            error = null;
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
        finally
        {
            try
            {
                if (File.Exists(temporary)) File.Delete(temporary);
            }
            catch
            {
                // A stale settings temp file is harmless and must not mask the real result.
            }
        }
    }

    private static void ReplaceAtomically(string temporary, string path)
    {
        if (OperatingSystem.IsWindows() && File.Exists(path))
        {
            // ReplaceFileW is a single atomic swap on NTFS, whereas overwrite-move
            // on Windows is a delete-then-rename sequence that can leave the
            // settings file missing entirely on a crash. No backup file is kept:
            // stale backups of settings serve no purpose and the contents of a
            // corrupt file are already preserved by the quarantine in Load.
            File.Replace(temporary, path, destinationBackupFileName: null);
            return;
        }

        // rename(2) is atomic on POSIX; on Windows MoveFileEx replace-existing is a
        // single metadata operation as well and is only used for the first save.
        File.Move(temporary, path, overwrite: true);
    }
}

internal sealed record JsonSettingsCorruption(string Path, string? BackupPath, string Error);
