using System.ComponentModel;
using System.Runtime.InteropServices;

namespace PhotoOrganizer.Core;

public enum DurabilityLevel
{
    /// <summary>The destination filesystem flushed the file to its permanent storage.</summary>
    FullSync,

    /// <summary>
    /// The destination filesystem cannot flush to its physical media (network mounts such as
    /// SMB or NFS). Every buffered byte was handed to the storage stack, but only with fsync.
    /// </summary>
    FlushOnly
}

public sealed record DurabilityResult(
    bool Success,
    string? Error = null,
    DurabilityLevel Level = DurabilityLevel.FullSync);

public enum FinalizeFileStatus
{
    Committed,
    DestinationExists,
    Failed
}

public sealed record FinalizeFileResult(
    FinalizeFileStatus Status,
    bool FinalPathCreated,
    string? Error = null);

public interface IFileDurabilityService
{
    FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc);

    DurabilityResult EnsureDurable(string filePath);
}

public sealed partial class PlatformFileDurabilityService : IFileDurabilityService
{
    private const uint MoveFileWriteThrough = 0x00000008;
    private const int FFullFsync = 51;
    private const int OpenReadOnly = 0;
    private const int OpenWriteOnly = 1;
    private const int PermissionDenied = 13;
    private const int InterruptedSystemCall = 4;
    private const int FileExistsError = 17;
    private const int OperationNotSupported = 45;
    private const int OperationNotSupportedOnSocket = 102;
    private const uint RenameExclusive = 0x00000004;

    public FinalizeFileResult FinalizeNewFile(string temporaryPath, string finalPath, DateTime lastWriteUtc)
    {
        var moved = false;

        try
        {
            if (!PathSafety.TryValidateDirectFilesystemPath(temporaryPath, out var temporaryPathError))
            {
                return new FinalizeFileResult(
                    FinalizeFileStatus.Failed,
                    false,
                    $"Temporary copy path is not direct: {temporaryPathError}");
            }

            if (!PathSafety.TryValidateDirectFilesystemPath(finalPath, out var finalPathError))
            {
                return new FinalizeFileResult(
                    FinalizeFileStatus.Failed,
                    false,
                    $"Final copy path is not direct: {finalPathError}");
            }

            if (OperatingSystem.IsWindows())
            {
                // Complete all writes and metadata updates while the transaction is
                // still private. Once MoveFileEx publishes the name, a concurrent
                // collision lookup may open it with Hashing's restrictive read share;
                // Windows must not be asked to update that same path afterwards.
                File.SetLastWriteTimeUtc(temporaryPath, lastWriteUtc);
                var temporaryDurability = EnsureDurable(temporaryPath);
                if (!temporaryDurability.Success)
                {
                    return new FinalizeFileResult(
                        FinalizeFileStatus.Failed,
                        false,
                        temporaryDurability.Error ?? "Temporary copy could not be committed durably.");
                }

                if (!MoveFileEx(temporaryPath, finalPath, MoveFileWriteThrough))
                {
                    var error = Marshal.GetLastPInvokeError();
                    if (File.Exists(finalPath) || Directory.Exists(finalPath))
                    {
                        return new FinalizeFileResult(FinalizeFileStatus.DestinationExists, false);
                    }

                    return new FinalizeFileResult(
                        FinalizeFileStatus.Failed,
                        false,
                        $"MOVEFILE_WRITE_THROUGH final move failed ({error}): {new Win32Exception(error).Message}");
                }

                moved = true;
                // MOVEFILE_WRITE_THROUGH flushes the already-durable file and the
                // rename metadata before returning, so no post-publish writer handle
                // can race a concurrent final-path hash.
                return new FinalizeFileResult(FinalizeFileStatus.Committed, true);
            }

            if (OperatingSystem.IsMacOS())
            {
                // macOS's managed no-replace move is not an atomic claim when
                // concurrent renames target the same path. Stage all metadata and data
                // durability privately, then use renamex_np's RENAME_EXCL so exactly one
                // transaction can publish this name. Filesystems that do not implement
                // RENAME_EXCL fall back to the managed move further down.
                File.SetLastWriteTimeUtc(temporaryPath, lastWriteUtc);
                var temporaryDurability = EnsureDurable(temporaryPath);
                if (!temporaryDurability.Success)
                {
                    return new FinalizeFileResult(
                        FinalizeFileStatus.Failed,
                        false,
                        temporaryDurability.Error ?? "Temporary copy could not be committed durably.");
                }

                var renameResult = RenameMac(temporaryPath, finalPath, RenameExclusive);
                if (renameResult != 0)
                {
                    var error = Marshal.GetLastPInvokeError();
                    if (error == FileExistsError || File.Exists(finalPath) || Directory.Exists(finalPath))
                    {
                        return new FinalizeFileResult(FinalizeFileStatus.DestinationExists, false);
                    }

                    if (!IsOperationUnsupported(error))
                    {
                        return new FinalizeFileResult(
                            FinalizeFileStatus.Failed,
                            false,
                            $"macOS exclusive final move failed (errno {error}): {new Win32Exception(error).Message}");
                    }

                    // Network mounts do not implement renamex_np(RENAME_EXCL) and offer no
                    // hard links either, so no filesystem-level atomic claim exists there.
                    // The managed no-replace move still refuses to clobber an existing file,
                    // and the copy loop turns that refusal into a fresh collision resolution.
                    // Only an import racing this exact name inside the check-then-rename
                    // window loses the exclusive claim, which is the behaviour this app had
                    // before the atomic claim was introduced.
                    try
                    {
                        File.Move(temporaryPath, finalPath, overwrite: false);
                    }
                    catch (IOException) when (File.Exists(finalPath) || Directory.Exists(finalPath))
                    {
                        return new FinalizeFileResult(FinalizeFileStatus.DestinationExists, false);
                    }
                    catch (Exception ex)
                    {
                        return new FinalizeFileResult(
                            FinalizeFileStatus.Failed,
                            false,
                            $"Managed no-replace final move failed: {ex.Message}");
                    }
                }

                moved = true;
                if (!PathSafety.TryValidateDirectFilesystemPath(finalPath, out finalPathError))
                {
                    return new FinalizeFileResult(
                        FinalizeFileStatus.Failed,
                        true,
                        $"Final copy path changed before durability synchronization: {finalPathError}");
                }

                // The exclusive rename publishes an already-durable immutable file.
                // No post-publish writer handle is needed; this final read-only
                // durability pass persists the new directory entry and file state.
                var finalDurability = EnsureDurable(finalPath);
                if (!finalDurability.Success)
                {
                    return new FinalizeFileResult(
                        FinalizeFileStatus.Failed,
                        true,
                        finalDurability.Error ?? "Finalized file could not be committed durably.");
                }

                return new FinalizeFileResult(FinalizeFileStatus.Committed, true);
            }

            try
            {
                File.Move(temporaryPath, finalPath, overwrite: false);
            }
            catch (IOException) when (File.Exists(finalPath) || Directory.Exists(finalPath))
            {
                return new FinalizeFileResult(FinalizeFileStatus.DestinationExists, false);
            }

            moved = true;
            if (!PathSafety.TryValidateDirectFilesystemPath(finalPath, out finalPathError))
            {
                return new FinalizeFileResult(
                    FinalizeFileStatus.Failed,
                    true,
                    $"Final copy path changed before metadata update: {finalPathError}");
            }

            File.SetLastWriteTimeUtc(finalPath, lastWriteUtc);

            var durability = EnsureDurable(finalPath);
            if (!durability.Success)
            {
                return new FinalizeFileResult(
                    FinalizeFileStatus.Failed,
                    true,
                    durability.Error ?? "Finalized file could not be committed durably.");
            }

            return new FinalizeFileResult(FinalizeFileStatus.Committed, true);
        }
        catch (Exception ex)
        {
            return new FinalizeFileResult(
                FinalizeFileStatus.Failed,
                moved,
                $"Durable finalization failed: {ex.Message}");
        }
    }

    public DurabilityResult EnsureDurable(string filePath)
    {
        try
        {
            var fullPath = Path.GetFullPath(filePath);
            if (!PathSafety.TryValidateDirectFilesystemPath(fullPath, out var pathError))
            {
                return new DurabilityResult(false, $"Destination path is not direct: {pathError}");
            }

            if (!File.Exists(fullPath))
            {
                return new DurabilityResult(false, "Destination file no longer exists while establishing durability.");
            }

            if (OperatingSystem.IsWindows())
            {
                using var stream = new FileStream(
                    fullPath,
                    FileMode.Open,
                    FileAccess.ReadWrite,
                    FileShare.Read,
                    bufferSize: 1,
                    FileOptions.WriteThrough);
                stream.Flush(flushToDisk: true);
                return new DurabilityResult(true);
            }

            if (OperatingSystem.IsMacOS())
            {
                var parent = Path.GetDirectoryName(fullPath);
                if (string.IsNullOrWhiteSpace(parent))
                {
                    return new DurabilityResult(false, "Destination parent directory could not be resolved for durable commit.");
                }

                // Push the rename/directory-entry metadata to the device first. F_FULLFSYNC
                // on the finalized file then drains the device queue, covering that prior fsync
                // as well as the finalized file's data and timestamp metadata.
                var directorySync = SynchronizeMacDirectory(parent);
                if (!directorySync.Success)
                {
                    return directorySync;
                }

                return FullFsyncMacFile(fullPath);
            }

            // The shipping targets are Windows and macOS. Keep non-shipping Unix CI
            // functional with the strongest portable .NET flush available.
            using (var stream = new FileStream(
                       fullPath,
                       FileMode.Open,
                       FileAccess.ReadWrite,
                       FileShare.Read,
                       bufferSize: 1,
                       FileOptions.WriteThrough))
            {
                stream.Flush(flushToDisk: true);
            }

            return new DurabilityResult(true);
        }
        catch (Exception ex)
        {
            return new DurabilityResult(false, $"Destination durability flush failed: {ex.Message}");
        }
    }

    private static DurabilityResult SynchronizeMacDirectory(string directoryPath)
    {
        var descriptor = OpenMac(directoryPath, OpenReadOnly);
        if (descriptor < 0)
        {
            var error = Marshal.GetLastPInvokeError();
            return MacFailure("open parent directory", error);
        }

        try
        {
            while (FsyncMac(descriptor) != 0)
            {
                var error = Marshal.GetLastPInvokeError();
                if (error == InterruptedSystemCall)
                {
                    continue;
                }

                return MacFailure("fsync parent directory", error);
            }

            return new DurabilityResult(true);
        }
        finally
        {
            _ = CloseMac(descriptor);
        }
    }

    private static DurabilityResult FullFsyncMacFile(string filePath)
    {
        // F_FULLFSYNC only needs a descriptor for the finalized file. Opening it
        // read-only also supports immutable or permission-read-only verified backups
        // without changing their bytes, permissions, or flags.
        var descriptor = OpenMac(filePath, OpenReadOnly);
        if (descriptor < 0)
        {
            var error = Marshal.GetLastPInvokeError();
            return MacFailure("open finalized file for durable synchronization", error);
        }

        try
        {
            while (FcntlMac(descriptor, FFullFsync) != 0)
            {
                var error = Marshal.GetLastPInvokeError();
                if (error == InterruptedSystemCall)
                {
                    continue;
                }

                if (IsOperationUnsupported(error))
                {
                    // Network mounts (SMB/NFS) answer ENOTSUP for F_FULLFSYNC because they
                    // cannot flush a remote device's cache. fsync still hands every buffered
                    // byte to the destination and asks it to flush, which is the strongest
                    // commitment such a filesystem can make. Report that weaker level instead
                    // of failing the copy or claiming a media flush that never happened.
                    return FlushMacFile(descriptor);
                }

                if (error == PermissionDenied)
                {
                    // macOS 27 smbfs implements F_FULLFSYNC but rejects it with EACCES on a
                    // read-only descriptor. Retry on a write descriptor (no truncation, no
                    // writes). A file that cannot be opened for writing (read-only verified
                    // backup) still gets fsync and reports the weaker flush-only level.
                    return FullFsyncMacFileForWrite(filePath, descriptor);
                }

                return MacFailure("F_FULLFSYNC finalized file", error);
            }

            return new DurabilityResult(true);
        }
        finally
        {
            _ = CloseMac(descriptor);
        }
    }

    private static DurabilityResult FullFsyncMacFileForWrite(string filePath, int readOnlyDescriptor)
    {
        var descriptor = OpenMac(filePath, OpenWriteOnly);
        if (descriptor < 0)
        {
            return FlushMacFile(readOnlyDescriptor);
        }

        try
        {
            while (FcntlMac(descriptor, FFullFsync) != 0)
            {
                var error = Marshal.GetLastPInvokeError();
                if (error == InterruptedSystemCall)
                {
                    continue;
                }

                if (IsOperationUnsupported(error) || error == PermissionDenied)
                {
                    return FlushMacFile(descriptor);
                }

                return MacFailure("F_FULLFSYNC finalized file", error);
            }

            return new DurabilityResult(true);
        }
        finally
        {
            _ = CloseMac(descriptor);
        }
    }

    /// <summary>
    /// macOS answers ENOTSUP (45) or EOPNOTSUPP (102) when the destination filesystem does
    /// not implement a requested operation. HFS, FAT, UDF and APFS implement F_FULLFSYNC and
    /// renamex_np(RENAME_EXCL); SMB and NFS mounts implement neither.
    /// </summary>
    public static bool IsOperationUnsupported(int error) =>
        error is OperationNotSupported or OperationNotSupportedOnSocket;

    private static DurabilityResult FlushMacFile(int descriptor)
    {
        while (FsyncMac(descriptor) != 0)
        {
            var error = Marshal.GetLastPInvokeError();
            if (error == InterruptedSystemCall)
            {
                continue;
            }

            return MacFailure("fsync finalized file", error);
        }

        return new DurabilityResult(true, null, DurabilityLevel.FlushOnly);
    }

    private static DurabilityResult MacFailure(string operation, int error) =>
        new(false, $"macOS {operation} failed (errno {error}).");

    [LibraryImport("kernel32.dll", EntryPoint = "MoveFileExW", SetLastError = true, StringMarshalling = StringMarshalling.Utf16)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool MoveFileEx(string existingFileName, string newFileName, uint flags);

    [LibraryImport("/usr/lib/libSystem.B.dylib", EntryPoint = "renamex_np", SetLastError = true, StringMarshalling = StringMarshalling.Utf8)]
    private static partial int RenameMac(string existingFileName, string newFileName, uint flags);

    [LibraryImport("/usr/lib/libSystem.B.dylib", EntryPoint = "open", SetLastError = true, StringMarshalling = StringMarshalling.Utf8)]
    private static partial int OpenMac(string path, int flags);

    [LibraryImport("/usr/lib/libSystem.B.dylib", EntryPoint = "fsync", SetLastError = true)]
    private static partial int FsyncMac(int fileDescriptor);

    [LibraryImport("/usr/lib/libSystem.B.dylib", EntryPoint = "fcntl", SetLastError = true)]
    private static partial int FcntlMac(int fileDescriptor, int command);

    [LibraryImport("/usr/lib/libSystem.B.dylib", EntryPoint = "close", SetLastError = true)]
    private static partial int CloseMac(int fileDescriptor);
}
