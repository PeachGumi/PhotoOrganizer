using System.Globalization;
using System.Management;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public sealed class PlatformStorageVolumeProvider : IStorageVolumeProvider
{
    public StringComparison PathComparison => OperatingSystem.IsWindows()
        ? StringComparison.OrdinalIgnoreCase
        : StringComparison.Ordinal;

    public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
    {
        return OperatingSystem.IsMacOS()
            ? GetMacMountedVolumes()
            : GetWindowsMountedVolumes();
    }

    [SupportedOSPlatform("macos")]
    private IReadOnlyList<MountedVolumeInfo> GetMacMountedVolumes()
    {
        // DriveInfo.GetDrives() never reports smbfs/nfs mounts on macOS, so the
        // kernel mount table is the only complete enumeration. Without it a network
        // destination resolves to the root volume by longest-prefix matching and
        // inherits the internal drive's identity (review 04 H1).
        List<MacStorageIdentityReader.MacMountInfo> mounts;
        try
        {
            mounts = MacStorageIdentityReader.EnumerateMounts().ToList();
        }
        catch
        {
            // Enumeration failure cannot be allowed to manufacture or preserve an
            // unverified identity. Callers treat an empty set as fail-closed.
            return [];
        }

        var volumes = new List<MountedVolumeInfo>();
        foreach (var mount in mounts)
        {
            try
            {
                var root = PathSafety.Normalize(mount.MountPoint);
                var isNetwork = MacNetworkVolumeIdentity.IsNetworkFileSystemType(mount.FileSystemType);

                // Local volumes keep the historical scope: the root filesystem and
                // direct /Volumes mounts. Network mounts are accepted wherever they
                // hang (macOS also mounts network shares outside /Volumes, e.g. in
                // the home directory) because attributing them to the root volume
                // would repeat the misidentification this enumeration fixes.
                if (!isNetwork
                    && root != "/"
                    && !root.StartsWith("/Volumes/", StringComparison.Ordinal))
                {
                    continue;
                }

                if (!Directory.Exists(root)) continue;

                string? fingerprint;
                string? physicalDeviceFingerprint;
                if (isNetwork)
                {
                    var identity = MacNetworkVolumeIdentity.Create(mount.FileSystemType, mount.MountedFrom);
                    fingerprint = identity?.VolumeFingerprint;
                    physicalDeviceFingerprint = identity?.PhysicalDeviceFingerprint;
                }
                else
                {
                    // Query Disk Arbitration directly on every refresh: no subprocess
                    // startup cost and no stale identity cache between safety checks.
                    var identity = MacStorageIdentityReader.Read(root);
                    fingerprint = identity?.VolumeFingerprint;
                    physicalDeviceFingerprint = identity?.PhysicalDeviceFingerprint;
                }

                if (string.IsNullOrWhiteSpace(fingerprint)) continue;

                volumes.Add(new MountedVolumeInfo(
                    root,
                    fingerprint,
                    root.StartsWith("/Volumes/", StringComparison.Ordinal),
                    string.Equals("/", root, PathComparison),
                    physicalDeviceFingerprint));
            }
            catch
            {
                // Identity enumeration is fail-closed. Unreadable volumes are not candidates.
            }
        }

        return volumes;
    }

    private IReadOnlyList<MountedVolumeInfo> GetWindowsMountedVolumes()
    {
        if (!OperatingSystem.IsWindows()) return [];

        var systemRoot = Path.GetPathRoot(Environment.SystemDirectory);

        DriveInfo[] drives;
        try
        {
            drives = DriveInfo.GetDrives();
        }
        catch
        {
            // Enumeration failure cannot be allowed to manufacture or preserve an
            // unverified identity. Callers treat an empty set as fail-closed.
            return [];
        }

        var volumes = new List<MountedVolumeInfo>();
        foreach (var drive in drives)
        {
            try
            {
                if (!drive.IsReady) continue;
                var root = PathSafety.Normalize(drive.RootDirectory.FullName);

                var fingerprint = TryGetWindowsVolumeGuid(root);
                var physicalDeviceFingerprint = TryGetWindowsPhysicalDiskFingerprint(root);
                if (string.IsNullOrWhiteSpace(fingerprint)) continue;

                var isSystem = !string.IsNullOrWhiteSpace(systemRoot)
                    && string.Equals(PathSafety.Normalize(systemRoot), root, PathComparison);

                volumes.Add(new MountedVolumeInfo(
                    root,
                    fingerprint,
                    drive.DriveType == DriveType.Removable,
                    isSystem,
                    physicalDeviceFingerprint));
            }
            catch
            {
                // Identity enumeration is fail-closed. Unreadable volumes are not candidates.
            }
        }

        return volumes;
    }

    public MountedVolumeInfo? ResolveVolumeForPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) return null;

        string current;
        try
        {
            current = PathSafety.Normalize(path);
        }
        catch
        {
            return null;
        }

        while (!File.Exists(current) && !Directory.Exists(current))
        {
            var parent = Directory.GetParent(current)?.FullName;
            if (string.IsNullOrWhiteSpace(parent) || string.Equals(parent, current, PathComparison)) break;
            current = parent;
        }

        if (!File.Exists(current) && !Directory.Exists(current)) return null;

        return GetMountedVolumes()
            .Where(v => PathSafety.IsSameOrDescendant(current, v.RootPath, PathComparison))
            .OrderByDescending(v => PathSafety.Normalize(v.RootPath).Length)
            .FirstOrDefault();
    }

    private static string? TryGetWindowsVolumeGuid(string root)
    {
        var mountPoint = root.EndsWith('\\') ? root : root + "\\";
        var buffer = new StringBuilder(1024);
        return GetVolumeNameForVolumeMountPoint(mountPoint, buffer, (uint)buffer.Capacity)
            ? "windows-volume:" + buffer.ToString()
            : null;
    }

    [SupportedOSPlatform("windows")]
    private static string? TryGetWindowsPhysicalDiskFingerprint(string root)
    {
        try
        {
            var logicalDeviceId = Path.GetPathRoot(root)?.TrimEnd('\\');
            if (string.IsNullOrWhiteSpace(logicalDeviceId) || logicalDeviceId.Length != 2 || logicalDeviceId[1] != ':')
            {
                return null;
            }

            var query = $"ASSOCIATORS OF {{Win32_LogicalDisk.DeviceID='{logicalDeviceId}'}} WHERE AssocClass=Win32_LogicalDiskToPartition";
            using var searcher = new ManagementObjectSearcher("root\\CIMV2", query);
            using var results = searcher.Get();
            var diskIndices = new SortedSet<uint>();

            foreach (ManagementObject partition in results)
            {
                using (partition)
                {
                    var diskIndex = partition["DiskIndex"];
                    if (diskIndex is null) continue;
                    diskIndices.Add(Convert.ToUInt32(diskIndex, CultureInfo.InvariantCulture));
                }
            }

            // A volume backed by multiple physical disks cannot be represented by
            // one unambiguous physical-device identity. Fail closed rather than risk
            // accepting a destination that overlaps the camera-card disk.
            if (diskIndices.Count != 1) return null;

            // A disk number also exists for VHDs and Storage Spaces. It proves
            // physical independence only when the OS identifies a physical bus.
            using var diskSearcher = new ManagementObjectSearcher(
                @"root\Microsoft\Windows\Storage",
                $"SELECT BusType FROM MSFT_Disk WHERE Number = {diskIndices.Min.ToString(CultureInfo.InvariantCulture)}");
            using var disks = diskSearcher.Get();
            if (disks.Count != 1) return null;
            foreach (ManagementObject disk in disks)
            {
                using (disk)
                {
                    var value = disk["BusType"];
                    if (value is null || !IsIndependentPhysicalBusType(Convert.ToUInt16(value, CultureInfo.InvariantCulture)))
                        return null;
                }
            }
            return $"windows-physical-disk:{diskIndices.Min}";
        }
        catch
        {
            // Physical identity is a safety signal. Callers fail closed when unavailable.
        }

        return null;
    }

    // MSFT_Disk bus types: unknown, RAID/iSCSI, virtual/file-backed, and Storage
    // Spaces do not expose a single independent physical device through this adapter.
    internal static bool IsIndependentPhysicalBusType(ushort busType) =>
        busType is >= 1 and <= 7 or >= 10 and <= 13 or 17;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetVolumeNameForVolumeMountPoint(
        string lpszVolumeMountPoint,
        StringBuilder lpszVolumeName,
        uint cchBufferLength);
}
