using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

namespace PhotoOrganizer.App;

/// <summary>Reads fresh OS identities without launching diskutil or caching mount state.</summary>
[SupportedOSPlatform("macos")]
internal static class MacStorageIdentityReader
{
    private const string DiskArbitration = "/System/Library/Frameworks/DiskArbitration.framework/DiskArbitration";
    private const string CoreFoundation = "/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation";
    private const string IOKit = "/System/Library/Frameworks/IOKit.framework/IOKit";
    private const uint Utf8 = 0x08000100;

    public static MacStorageIdentity? Read(string root)
    {
        var owned = new List<IntPtr>();
        var library = IntPtr.Zero;
        IntPtr Own(IntPtr value) { if (value != IntPtr.Zero) owned.Add(value); return value; }
        try
        {
            library = NativeLibrary.Load(DiskArbitration);
            var session = Own(DASessionCreate(IntPtr.Zero));
            if (session == IntPtr.Zero) return null;
            var bytes = Encoding.UTF8.GetBytes(root);
            var url = Own(CFURLCreateFromFileSystemRepresentation(IntPtr.Zero, bytes, bytes.Length, true));
            if (url == IntPtr.Zero) return null;
            var disk = Own(DADiskCreateFromVolumePath(IntPtr.Zero, session, url));
            if (disk == IntPtr.Zero) return null;
            var description = Own(DADiskCopyDescription(disk));
            if (description == IntPtr.Zero) return null;

            string? ReadUuid(string symbol)
            {
                var key = Marshal.ReadIntPtr(NativeLibrary.GetExport(library, symbol));
                var value = CFDictionaryGetValue(description, key);
                if (value == IntPtr.Zero || CFGetTypeID(value) != CFUUIDGetTypeID()) return null;
                var text = Own(CFUUIDCreateString(IntPtr.Zero, value));
                if (text == IntPtr.Zero) return null;
                var buffer = new byte[128];
                if (!CFStringGetCString(text, buffer, buffer.Length, Utf8)) return null;
                var end = Array.IndexOf(buffer, (byte)0);
                return end > 0 ? Encoding.UTF8.GetString(buffer, 0, end) : null;
            }

            var volume = ReadUuid("kDADiskDescriptionVolumeUUIDKey")
                ?? ReadUuid("kDADiskDescriptionMediaUUIDKey")
                ?? Marshal.PtrToStringUTF8(DADiskGetBSDName(disk));
            if (string.IsNullOrWhiteSpace(volume)) return null;
            var physical = ReadPhysicalDisk(disk);
            return new MacStorageIdentity("mac-volume:" + volume,
                string.IsNullOrWhiteSpace(physical) ? null : "mac-whole-disk:" + physical);
        }
        catch
        {
            // An unavailable framework or identity is not proof that a volume is safe.
            return null;
        }
        finally
        {
            for (var index = owned.Count - 1; index >= 0; index--) CFRelease(owned[index]);
            if (library != IntPtr.Zero) NativeLibrary.Free(library);
        }
    }

    private static string? ReadPhysicalDisk(IntPtr disk)
    {
        var current = DADiskCopyIOMedia(disk);
        var owned = new List<IntPtr>();
        IntPtr Key(string value)
        {
            var key = CFStringCreateWithCString(IntPtr.Zero, value, Utf8);
            if (key == IntPtr.Zero) throw new InvalidOperationException("Unable to create an IOKit property key.");
            owned.Add(key);
            return key;
        }
        IntPtr Property(IntPtr key)
        {
            var value = IORegistryEntryCreateCFProperty(current, key, IntPtr.Zero, 0);
            if (value != IntPtr.Zero) owned.Add(value);
            return value;
        }
        static bool IsTrue(IntPtr value) => value != IntPtr.Zero
            && CFGetTypeID(value) == CFBooleanGetTypeID() && CFBooleanGetValue(value);
        static string? ReadString(IntPtr value)
        {
            if (value == IntPtr.Zero || CFGetTypeID(value) != CFStringGetTypeID()) return null;
            var buffer = new byte[256];
            if (!CFStringGetCString(value, buffer, buffer.Length, Utf8)) return null;
            var end = Array.IndexOf(buffer, (byte)0);
            return end > 0 ? Encoding.UTF8.GetString(buffer, 0, end) : null;
        }

        try
        {
            var wholeKey = Key("Whole");
            var nameKey = Key("BSD Name");
            var compositeKey = Key("APFSComposited");
            var protocolKey = Key("Protocol Characteristics");
            var interconnectKey = Key("Physical Interconnect");
            string? wholeDisk = null;

            // APFS containers are themselves marked Whole. Follow the unique I/O
            // ancestry through them to the actual block device; different APFS
            // containers on the same disk must have the same physical fingerprint.
            for (var depth = 0; current != 0 && depth < 128; depth++)
            {
                if (IsTrue(Property(compositeKey))) return null;
                if (IOObjectConformsTo(current, "IOMedia") && IsTrue(Property(wholeKey)))
                {
                    wholeDisk = ReadString(Property(nameKey));
                    if (wholeDisk is null) return null;
                }

                if (IOObjectConformsTo(current, "IOBlockStorageDevice"))
                {
                    var protocol = Property(protocolKey);
                    if (protocol == IntPtr.Zero || CFGetTypeID(protocol) != CFDictionaryGetTypeID()) return null;
                    var interconnect = ReadString(CFDictionaryGetValue(protocol, interconnectKey));
                    // File-backed images and RAM disks cannot prove an independent
                    // physical backup, even though they have their own BSD disk ID.
                    return string.IsNullOrWhiteSpace(interconnect) || interconnect == "Virtual Interface"
                        ? null
                        : wholeDisk;
                }

                if (IORegistryEntryGetParentIterator(current, "IOService", out var iterator) != 0) return null;
                uint parent = 0;
                try
                {
                    parent = IOIteratorNext(iterator);
                    var other = IOIteratorNext(iterator);
                    var ambiguous = other != 0;
                    if (other != 0) IOObjectRelease(other);
                    if (parent == 0 || ambiguous || !IOIteratorIsValid(iterator)) return null;
                    IOObjectRelease(current);
                    current = parent;
                    parent = 0;
                }
                finally
                {
                    if (parent != 0) IOObjectRelease(parent);
                    IOObjectRelease(iterator);
                }
            }
            return null;
        }
        finally
        {
            if (current != 0) IOObjectRelease(current);
            for (var index = owned.Count - 1; index >= 0; index--) CFRelease(owned[index]);
        }
    }


    internal sealed record MacMountInfo(string MountPoint, string FileSystemType, string MountedFrom);

    // LP64 statfs layout from <sys/mount.h> (64-bit inode variant used on all
    // supported macOS systems). Verified against actual getfsstat output.
    private const int StatfsSize = 2168;
    private const int StatfsFsTypeOffset = 72;   // f_fstypename[16]
    private const int StatfsMntOnOffset = 88;    // f_mntonname[1024]
    private const int StatfsMntFromOffset = 1112; // f_mntfromname[1024]

    // MNT_NOWAIT from <sys/mount.h>. The value 1 would be MNT_WAIT, which syncs
    // every filesystem first and can block enumeration on an unresponsive server.
    private const int MntNowait = 2;
    internal static int GetfsstatFlags => MntNowait;

    internal delegate int GetfsstatNativeDelegate(IntPtr buffer, int bufferSize, int flags);

    /// <summary>
    /// Selects the correct getfsstat(2) entry point for the process architecture.
    /// x86_64 libSystem exposes the 64-bit-inode statfs layout this reader decodes
    /// only through getfsstat$INODE64; its unversioned getfsstat is the legacy
    /// smaller-struct variant. arm64 libSystem has a single modern unversioned
    /// getfsstat and no $INODE64 symbol at all, so the suffixed entry point must
    /// never be referenced there.
    /// </summary>
    internal static GetfsstatNativeDelegate ResolveGetfsstat(Architecture architecture) =>
        architecture == Architecture.X64 ? getfsstatInode64 : getfsstat;

    /// <summary>
    /// Enumerates the live kernel mount table with getfsstat(2). DriveInfo does not
    /// report smbfs/nfs mounts on macOS, so network volumes must be read here.
    /// MNT_NOWAIT avoids blocking on filesystems that would otherwise sync first.
    /// </summary>
    public static IReadOnlyList<MacMountInfo> EnumerateMounts()
    {
        if (!OperatingSystem.IsMacOS()) return [];

        var nativeGetfsstat = ResolveGetfsstat(RuntimeInformation.ProcessArchitecture);
        var count = nativeGetfsstat(IntPtr.Zero, 0, GetfsstatFlags);
        if (count <= 0) return [];

        var buffer = Marshal.AllocHGlobal(StatfsSize * (count + 8));
        try
        {
            var filled = nativeGetfsstat(buffer, StatfsSize * (count + 8), GetfsstatFlags);
            if (filled <= 0) return [];

            var mounts = new List<MacMountInfo>(filled);
            for (var index = 0; index < filled; index++)
            {
                var entry = IntPtr.Add(buffer, StatfsSize * index);
                var fstype = ReadCString(entry, StatfsFsTypeOffset, 16);
                var on = ReadCString(entry, StatfsMntOnOffset, 1024);
                var from = ReadCString(entry, StatfsMntFromOffset, 1024);
                if (string.IsNullOrWhiteSpace(on) || string.IsNullOrWhiteSpace(fstype)) continue;
                mounts.Add(new MacMountInfo(on, fstype, from));
            }
            return mounts;
        }
        catch
        {
            // Mount enumeration is fail-closed; an empty table never manufactures identity.
            return [];
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
        }
    }

    private static string ReadCString(IntPtr entry, int offset, int maxLength)
    {
        var bytes = new byte[maxLength];
        Marshal.Copy(IntPtr.Add(entry, offset), bytes, 0, maxLength);
        var end = Array.IndexOf(bytes, (byte)0);
        if (end < 0) end = maxLength;
        return end == 0 ? string.Empty : Encoding.UTF8.GetString(bytes, 0, end);
    }

    // The plain symbol is the only getfsstat on arm64. On x86_64 it is the legacy
    // non-INODE64 variant and must not be used for the 2168-byte layout.
    [DllImport("libSystem.dylib", EntryPoint = "getfsstat")]
    private static extern int getfsstat(IntPtr buffer, int bufferSize, int flags);
    // x86_64 libSystem only; the $INODE64 symbol does not exist on arm64, so this
    // entry point must never be selected there.
    [DllImport("libSystem.dylib", EntryPoint = "getfsstat$INODE64")]
    private static extern int getfsstatInode64(IntPtr buffer, int bufferSize, int flags);
    [DllImport(DiskArbitration)] private static extern IntPtr DASessionCreate(IntPtr allocator);
    [DllImport(DiskArbitration)] private static extern IntPtr DADiskCreateFromVolumePath(IntPtr allocator, IntPtr session, IntPtr path);
    [DllImport(DiskArbitration)] private static extern IntPtr DADiskCopyDescription(IntPtr disk);
    [DllImport(DiskArbitration)] private static extern uint DADiskCopyIOMedia(IntPtr disk);
    [DllImport(DiskArbitration)] private static extern IntPtr DADiskGetBSDName(IntPtr disk);
    [DllImport(CoreFoundation)]
    private static extern IntPtr CFURLCreateFromFileSystemRepresentation(
        IntPtr allocator, byte[] bytes, nint length, [MarshalAs(UnmanagedType.I1)] bool isDirectory);
    [DllImport(CoreFoundation)] private static extern IntPtr CFDictionaryGetValue(IntPtr dictionary, IntPtr key);
    [DllImport(CoreFoundation)] private static extern nuint CFGetTypeID(IntPtr value);
    [DllImport(CoreFoundation)] private static extern nuint CFUUIDGetTypeID();
    [DllImport(CoreFoundation)] private static extern nuint CFStringGetTypeID();
    [DllImport(CoreFoundation)] private static extern nuint CFBooleanGetTypeID();
    [DllImport(CoreFoundation)] private static extern nuint CFDictionaryGetTypeID();
    [DllImport(CoreFoundation)]
    [return: MarshalAs(UnmanagedType.I1)]
    private static extern bool CFBooleanGetValue(IntPtr value);
    [DllImport(CoreFoundation)] private static extern IntPtr CFStringCreateWithCString(IntPtr allocator, string text, uint encoding);
    [DllImport(CoreFoundation)] private static extern IntPtr CFUUIDCreateString(IntPtr allocator, IntPtr uuid);
    [DllImport(CoreFoundation)]
    [return: MarshalAs(UnmanagedType.I1)]
    private static extern bool CFStringGetCString(IntPtr text, byte[] buffer, nint bufferSize, uint encoding);
    [DllImport(CoreFoundation)] private static extern void CFRelease(IntPtr value);
    [DllImport(IOKit)] private static extern bool IOObjectConformsTo(uint value, string className);
    [DllImport(IOKit)] private static extern int IOObjectRelease(uint value);
    [DllImport(IOKit)] private static extern int IORegistryEntryGetParentIterator(uint entry, string plane, out uint iterator);
    [DllImport(IOKit)] private static extern uint IOIteratorNext(uint iterator);
    [DllImport(IOKit)] private static extern bool IOIteratorIsValid(uint iterator);
    [DllImport(IOKit)] private static extern IntPtr IORegistryEntryCreateCFProperty(uint entry, IntPtr key, IntPtr allocator, uint options);
}

/// <summary>
/// Builds share-level identities for network filesystem volumes. The kernel mount
/// source (f_mntfromname) can carry the mounting account as userinfo; that part is
/// never propagated into fingerprints or logs. The identity depends only on the
/// filesystem type, server, and exported share path so that the same share mounted
/// by any account is the same volume, and so that no credential or user name can
/// persist in session fingerprints.
/// </summary>
internal sealed record MacNetworkVolumeIdentity(string VolumeFingerprint, string PhysicalDeviceFingerprint)
{
    public static bool IsNetworkFileSystemType(string fileSystemType) =>
        fileSystemType is "smbfs" or "nfs" or "afpfs" or "webdav";

    public static MacNetworkVolumeIdentity? Create(string fileSystemType, string? mountedFrom)
    {
        var key = NormalizeShareKey(fileSystemType, mountedFrom);
        if (key is null) return null;

        // Both fingerprints intentionally identify the same share: a network volume
        // cannot prove a distinct backing device, and any fingerprint shared with a
        // physical drive would weaken the copy-to-separate-device invariant. The
        // prefixes keep a share strictly distinct from every mac-whole-disk identity.
        return new MacNetworkVolumeIdentity(
            "mac-network-volume:" + key,
            "mac-network-share:" + key);
    }

    private static string? NormalizeShareKey(string fileSystemType, string? mountedFrom)
    {
        if (!IsNetworkFileSystemType(fileSystemType) || string.IsNullOrWhiteSpace(mountedFrom)) return null;

        var source = mountedFrom.Trim();
        string host;
        string remainder;

        if (source.StartsWith("//", StringComparison.Ordinal))
        {
            // smbfs/afpfs: //user@host/share. The userinfo ends at the last '@'
            // before the first path separator and is always discarded.
            var afterSlashes = source.Substring(2);
            var slash = afterSlashes.IndexOf('/');
            var authority = slash < 0 ? afterSlashes : afterSlashes.Substring(0, slash);
            remainder = slash < 0 ? string.Empty : afterSlashes.Substring(slash);
            var at = authority.LastIndexOf('@');
            if (at >= 0) authority = authority.Substring(at + 1);
            host = authority;
        }
        else
        {
            // nfs: host:/export/path. webdav: scheme://user@host/path.
            var authorityStart = source.IndexOf("://", StringComparison.Ordinal) is var schemeIndex && schemeIndex >= 0
                ? schemeIndex + 3
                : 0;
            var rest = source.Substring(authorityStart);
            var slash = rest.IndexOf('/');
            var colon = rest.IndexOf(':');
            var separator = slash >= 0 && colon >= 0 ? Math.Min(slash, colon)
                : Math.Max(slash, colon);
            var authority = separator < 0 ? rest : rest.Substring(0, separator);
            remainder = separator < 0 ? string.Empty : rest.Substring(separator);
            var at = authority.LastIndexOf('@');
            if (at >= 0) authority = authority.Substring(at + 1);
            host = authority;
        }

        if (string.IsNullOrWhiteSpace(host) || string.IsNullOrWhiteSpace(remainder)) return null;
        if (host.IndexOf('@') >= 0) return null;

        return fileSystemType + ":" + host.ToLowerInvariant() + remainder;
    }
}

