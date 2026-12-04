using System.Security.Cryptography;
using System.Text;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

/// <summary>
/// Owns the local camera staging tree (CameraStaging/&lt;deviceKey&gt;/batch-&lt;guid&gt;/...). Files are first
/// downloaded to a .camera-partial-* name and then moved to their final relative path without
/// overwriting or colliding with anything pre-existing. Verified files are deleted individually;
/// directories are never removed, and leftover batch roots are abandoned rather than cleaned.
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

    /// <summary>
    /// Creates a brand-new staging directory for one import batch. Every batch gets its own
    /// root so residue from interrupted runs is never scanned, reused, or deleted by a later
    /// run: without an original hash nothing in an old directory can be proven to be camera
    /// content, so it is simply abandoned in place.
    /// </summary>
    public string CreateBatchRoot(string deviceRoot)
    {
        if (!IsOwnedDirectory(deviceRoot)) throw new InvalidOperationException("Not a camera staging path.");
        var batchRoot = Path.Combine(deviceRoot, "batch-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(batchRoot);
        return batchRoot;
    }

    /// <summary>Allocates a unique partial path inside the device staging root.</summary>
    public string CreatePartialPath(string deviceRoot)
    {
        if (!IsOwnedDirectory(deviceRoot)) throw new InvalidOperationException("Not a camera staging path.");
        Directory.CreateDirectory(deviceRoot);
        return Path.Combine(deviceRoot, PartialPrefix + Guid.NewGuid().ToString("N"));
    }

    /// <summary>
    /// Moves a completed partial file to its final staging path. Returns false without
    /// touching anything when the final path is already occupied, whatever its size:
    /// name+size cannot prove content identity, so collisions are never reused, deleted,
    /// or overwritten.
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
            // The final name is already occupied. A size match proves nothing without an
            // original hash, so the existing file must not be passed off as the fresh
            // download, deleted, or overwritten: the transfer fails and the batch aborts.
            return false;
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
