using System.Security.Cryptography;
using System.Text;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

/// <summary>
/// Owns the local camera staging tree (CameraStaging/&lt;deviceKey&gt;/batch-&lt;guid&gt;/...). Files are first
/// downloaded to a .camera-partial-* name and then moved to their final relative path without
/// overwriting or colliding with anything pre-existing. Verified files are deleted individually.
/// Interrupted batch roots are never scanned or reused, but they are only temporary copies of
/// camera originals, so they are deleted wholesale at the next import start (the one moment no
/// transfer can be in flight) instead of piling up forever.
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
    /// root so residue from interrupted runs is never scanned or reused by a later run:
    /// without an original hash nothing in an old directory can be proven to be camera
    /// content. Abandoned roots are deleted by CleanupAbandonedBatches at the next import
    /// start, never during a transfer.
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
    public bool TryFinalizePartial(
        string partialPath,
        string stagingPath,
        long verifiedSize,
        DateTimeOffset? modified = null,
        DateTimeOffset? created = null)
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
        }
        catch
        {
            return false;
        }

        // The download stamped the file with the transfer time. Videos carry no EXIF, so
        // date resolution falls back to the mtime: without restoring the camera-reported
        // capture time the file would be filed under the import day. When the camera
        // reported nothing, the transfer time is the only timestamp available and stays.
        var captureTime = modified ?? created;
        if (captureTime is not null)
        {
            try
            {
                File.SetLastWriteTimeUtc(stagingPath, captureTime.Value.UtcDateTime);
            }
            catch
            {
                // A failed restore only affects folder placement accuracy, never bytes:
                // the verified copy itself is already complete and must not be failed here.
            }
        }

        return true;
    }

    /// <summary>
    /// Deletes every abandoned batch-* root of one device. Staging is only a temporary copy
    /// of camera originals, never the only instance of user data, so residue can be removed
    /// wholesale — but only here, at import start, when no transfer can be in flight.
    /// The walk never follows symbolic links and refuses any batch containing one, any
    /// batch-named symlink itself, and anything outside the app-owned staging root.
    /// </summary>
    public CameraStagingCleanupResult CleanupAbandonedBatches(string deviceRoot)
    {
        var deleted = 0;
        var failures = 0;

        if (!IsOwnedDirectory(deviceRoot) || !PathSafety.TryValidateDirectFilesystemPath(deviceRoot, out _))
        {
            return new CameraStagingCleanupResult(0, 1);
        }

        IEnumerable<string> children;
        try
        {
            if (!Directory.Exists(deviceRoot)) return new CameraStagingCleanupResult(0, 0);
            children = Directory.EnumerateDirectories(deviceRoot);
        }
        catch
        {
            return new CameraStagingCleanupResult(0, 1);
        }

        foreach (var child in children)
        {
            if (!Path.GetFileName(child).StartsWith("batch-", StringComparison.Ordinal)) continue;
            if (!IsOwnedDirectory(child) || !PathSafety.TryValidateDirectFilesystemPath(child, out _))
            {
                // A batch-named symlink (or anything not confined to the staging root) is
                // never traversed: deleting through it would strike outside the staging tree.
                failures++;
                continue;
            }

            if (TryDeleteBatchTree(child))
            {
                deleted++;
            }
            else
            {
                failures++;
            }
        }

        return new CameraStagingCleanupResult(deleted, failures);
    }

    /// <summary>
    /// Recursive post-order delete of one batch root. Any symbolic link inside the tree (or a
    /// non-empty remnant) fails the whole batch closed: partial deletion is still safe because
    /// every entry removed was verified to be a real file or directory inside the batch.
    /// </summary>
    private static bool TryDeleteBatchTree(string directory)
    {
        var clean = true;
        IEnumerable<string> entries;
        try
        {
            entries = Directory.EnumerateFileSystemEntries(directory).ToArray();
        }
        catch
        {
            return false;
        }

        foreach (var entry in entries)
        {
            FileAttributes attributes;
            try
            {
                attributes = File.GetAttributes(entry);
            }
            catch
            {
                clean = false;
                continue;
            }

            if ((attributes & FileAttributes.ReparsePoint) != 0)
            {
                // A symlink inside staging is an anomaly (the app never creates one). The
                // link itself is harmless, but following it would leave the staging root.
                clean = false;
                continue;
            }

            if ((attributes & FileAttributes.Directory) != 0)
            {
                if (!TryDeleteBatchTree(entry)) clean = false;
                continue;
            }

            try
            {
                File.Delete(entry);
            }
            catch
            {
                clean = false;
            }
        }

        if (!clean) return false;

        try
        {
            Directory.Delete(directory, recursive: false);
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

/// <summary>Outcome of one staging-residue sweep: removed batch roots and refused/failed entries.</summary>
public sealed record CameraStagingCleanupResult(int DeletedBatches, int Failures);
