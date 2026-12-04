using System.Security.Cryptography;
using System.Text;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

/// <summary>
/// Owns the local camera staging tree (CameraStaging/&lt;deviceKey&gt;/...). Files are first
/// downloaded to a .camera-partial-* name and then moved to their final relative path without
/// overwriting. Verified files are deleted individually; directories are never removed.
/// </summary>
public sealed class CameraStagingStore
{
    public const string PartialPrefix = ".camera-partial-";
    private const int FileNameHashLength = 16;

    private readonly string _root;
    private readonly StringComparison _comparison;

    public CameraStagingStore()
        : this(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "PhotoOrganizer",
            "CameraStaging"))
    {
    }

    public CameraStagingStore(string root)
    {
        _root = PathSafety.Normalize(root);
        _comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
    }

    public string Root => _root;

    /// <summary>Filesystem-safe per-device folder name derived from the stable device key.</summary>
    public string GetDeviceDirectoryName(string deviceKey)
    {
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(deviceKey)))
            .ToLowerInvariant()[..FileNameHashLength];
        return $"device-{hash}";
    }

    public string GetDeviceRoot(string deviceKey) =>
        Path.Combine(_root, GetDeviceDirectoryName(deviceKey));

    /// <summary>Creates the device staging root and removes stale in-flight partial files.</summary>
    public void PrepareDeviceRoot(string deviceRoot)
    {
        if (!IsOwnedDirectory(deviceRoot)) throw new InvalidOperationException("Not a camera staging path.");
        Directory.CreateDirectory(deviceRoot);
        CleanupPartials(deviceRoot);
    }

    /// <summary>Deletes .camera-partial-* files directly inside the device staging tree.</summary>
    public int CleanupPartials(string deviceRoot)
    {
        if (!IsOwnedDirectory(deviceRoot) || !Directory.Exists(deviceRoot)) return 0;

        var removed = 0;
        foreach (var file in Directory.EnumerateFiles(deviceRoot, PartialPrefix + "*", SearchOption.AllDirectories))
        {
            if (!TryDeleteOwnedRegularFile(file)) continue;
            removed++;
        }
        return removed;
    }

    /// <summary>Allocates a unique partial path inside the device staging root.</summary>
    public string CreatePartialPath(string deviceRoot)
    {
        if (!IsOwnedDirectory(deviceRoot)) throw new InvalidOperationException("Not a camera staging path.");
        Directory.CreateDirectory(deviceRoot);
        return Path.Combine(deviceRoot, PartialPrefix + Guid.NewGuid().ToString("N"));
    }

    /// <summary>
    /// Moves a completed partial file to its final staging path without overwriting.
    /// A stale final file whose length differs from the verified size is replaced by
    /// deleting it first; a matching file is left untouched and reused.
    /// Returns false when the final path could not be claimed.
    /// </summary>
    public bool TryFinalizePartial(string partialPath, string stagingPath, long verifiedSize)
    {
        if (!IsOwnedFile(partialPath) || !IsOwnedFile(stagingPath)) return false;
        if (!File.Exists(partialPath)) return false;

        try
        {
            var parent = Path.GetDirectoryName(stagingPath);
            if (!string.IsNullOrEmpty(parent)) Directory.CreateDirectory(parent);
        }
        catch
        {
            return false;
        }

        if (File.Exists(stagingPath))
        {
            try
            {
                if (new FileInfo(stagingPath).Length == verifiedSize)
                {
                    TryDeleteOwnedRegularFile(partialPath);
                    return true;
                }

                // Same-path leftover with different content. The staging tree is
                // app-owned scratch space, so the stale file may be discarded before
                // the no-overwrite move. Never touch anything outside the tree.
                if (!TryDeleteOwnedRegularFile(stagingPath)) return false;
            }
            catch
            {
                return false;
            }
        }

        try
        {
            File.Move(partialPath, stagingPath, overwrite: false);
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Deletes one verified staged file. Refuses anything outside the staging root,
    /// anything that traverses a symbolic link, and anything that is not a regular file.
    /// </summary>
    public bool TryDeleteStagedFile(string path) => TryDeleteOwnedRegularFile(path);

    private bool TryDeleteOwnedRegularFile(string path)
    {
        if (!IsOwnedFile(path)) return false;
        if (!PathSafety.TryValidateDirectFilesystemPath(path, out _)) return false;

        try
        {
            var info = new FileInfo(path);
            if (!info.Exists) return false;
            if ((info.Attributes & FileAttributes.ReparsePoint) != 0) return false;
            File.Delete(path);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private bool IsOwnedFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) return false;
        try
        {
            return PathSafety.IsSameOrDescendant(PathSafety.Normalize(path), _root, _comparison);
        }
        catch
        {
            return false;
        }
    }

    private bool IsOwnedDirectory(string deviceRoot) => IsOwnedFile(deviceRoot);
}
