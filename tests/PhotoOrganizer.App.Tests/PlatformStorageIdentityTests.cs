using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class PlatformStorageIdentityTests
{
    [TestMethod]
    public void SystemVolume_ResolvesVolumeAndPhysicalDeviceIdentity()
    {
        var provider = new PlatformStorageVolumeProvider();
        var path = GetSystemVolumePath();

        var volume = provider.ResolveVolumeForPath(path);

        Assert.IsNotNull(volume, $"Unable to resolve mounted volume for {path}.");
        Assert.IsFalse(string.IsNullOrWhiteSpace(volume.Fingerprint), "Mounted-volume identity is missing.");
        Assert.IsFalse(
            string.IsNullOrWhiteSpace(volume.PhysicalDeviceFingerprint),
            $"Physical-device identity is missing for {path} on {Environment.OSVersion}.");
    }

    [TestMethod]
    public void SystemVolume_RepeatedResolutionKeepsSameIdentity()
    {
        var provider = new PlatformStorageVolumeProvider();
        var path = GetSystemVolumePath();

        var first = provider.ResolveVolumeForPath(path);
        var second = provider.ResolveVolumeForPath(path);

        Assert.IsNotNull(first);
        Assert.IsNotNull(second);
        Assert.AreEqual(first.Fingerprint, second.Fingerprint);
        Assert.AreEqual(first.PhysicalDeviceFingerprint, second.PhysicalDeviceFingerprint);
    }

    [TestMethod]
    public void SystemVolume_AppearsInMountedVolumeSnapshotAndIsMarkedSystem()
    {
        var provider = new PlatformStorageVolumeProvider();
        var resolved = provider.ResolveVolumeForPath(GetSystemVolumePath());

        Assert.IsNotNull(resolved);
        var snapshot = provider.GetMountedVolumes();
        var sameRoot = snapshot.SingleOrDefault(volume =>
            string.Equals(
                PathSafety.Normalize(volume.RootPath),
                PathSafety.Normalize(resolved.RootPath),
                provider.PathComparison));

        Assert.IsNotNull(sameRoot);
        Assert.IsTrue(sameRoot.IsSystem);
        Assert.AreEqual(resolved.Fingerprint, sameRoot.Fingerprint);
        Assert.AreEqual(resolved.PhysicalDeviceFingerprint, sameRoot.PhysicalDeviceFingerprint);
    }

    [TestMethod]
    public void SystemVolume_UsesPlatformSpecificIdentityPrefixes()
    {
        var provider = new PlatformStorageVolumeProvider();
        var volume = provider.ResolveVolumeForPath(GetSystemVolumePath());

        Assert.IsNotNull(volume);
        if (OperatingSystem.IsWindows())
        {
            StringAssert.StartsWith(volume.Fingerprint, "windows-volume:");
            StringAssert.StartsWith(volume.PhysicalDeviceFingerprint!, "windows-physical-disk:");
        }
        else if (OperatingSystem.IsMacOS())
        {
            StringAssert.StartsWith(volume.Fingerprint, "mac-volume:");
            StringAssert.StartsWith(volume.PhysicalDeviceFingerprint!, "mac-whole-disk:");
        }
    }

    [TestMethod]
    public void ExistingFile_ResolvesToSameIdentityAsItsDirectory()
    {
        var provider = new PlatformStorageVolumeProvider();
        var directory = CreateTemporaryDirectory();
        var file = Path.Combine(directory, "probe.txt");
        File.WriteAllText(file, "identity-probe");

        try
        {
            var parentVolume = provider.ResolveVolumeForPath(directory);
            var fileVolume = provider.ResolveVolumeForPath(file);

            Assert.IsNotNull(parentVolume);
            Assert.IsNotNull(fileVolume);
            Assert.AreEqual(parentVolume.Fingerprint, fileVolume.Fingerprint);
            Assert.AreEqual(parentVolume.PhysicalDeviceFingerprint, fileVolume.PhysicalDeviceFingerprint);
            Assert.IsTrue(string.Equals(parentVolume.RootPath, fileVolume.RootPath, provider.PathComparison));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void MissingDestinationLeaf_UsesNearestExistingVolume()
    {
        var provider = new PlatformStorageVolumeProvider();
        var directory = CreateTemporaryDirectory();

        try
        {
            var missing = Path.Combine(directory, "future", "event", "JPG");
            var parentVolume = provider.ResolveVolumeForPath(directory);
            var missingVolume = provider.ResolveVolumeForPath(missing);

            Assert.IsNotNull(parentVolume);
            Assert.IsNotNull(missingVolume);
            Assert.AreEqual(parentVolume.Fingerprint, missingVolume.Fingerprint);
            Assert.AreEqual(parentVolume.PhysicalDeviceFingerprint, missingVolume.PhysicalDeviceFingerprint);
            Assert.IsTrue(string.Equals(parentVolume.RootPath, missingVolume.RootPath, provider.PathComparison));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void BlankPath_CannotResolveVolume()
    {
        var provider = new PlatformStorageVolumeProvider();

        Assert.IsNull(provider.ResolveVolumeForPath(string.Empty));
        Assert.IsNull(provider.ResolveVolumeForPath("   "));
    }

    [TestMethod]
    public void MountedVolumeSnapshot_NeverContainsBlankFingerprintOrRoot()
    {
        var provider = new PlatformStorageVolumeProvider();
        var snapshot = provider.GetMountedVolumes();

        Assert.IsTrue(snapshot.Count > 0);
        foreach (var volume in snapshot)
        {
            Assert.IsFalse(string.IsNullOrWhiteSpace(volume.RootPath));
            Assert.IsFalse(string.IsNullOrWhiteSpace(volume.Fingerprint));
        }
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void NetworkVolumes_AreEnumeratedWithServerShareIdentity()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Network-volume enumeration is macOS-specific.");
            return;
        }

        var provider = new PlatformStorageVolumeProvider();
        var mounts = MacStorageIdentityReader.EnumerateMounts()
            .Where(m => MacNetworkVolumeIdentity.IsNetworkFileSystemType(m.FileSystemType))
            .ToList();
        if (mounts.Count == 0)
        {
            Assert.Inconclusive("No network filesystem is currently mounted on this machine.");
            return;
        }

        var snapshot = provider.GetMountedVolumes();
        foreach (var mount in mounts)
        {
            var volume = snapshot.SingleOrDefault(v =>
                string.Equals(PathSafety.Normalize(v.RootPath), PathSafety.Normalize(mount.MountPoint), StringComparison.Ordinal));
            Assert.IsNotNull(volume,
                $"Network mount {mount.MountPoint} ({mount.FileSystemType}) must be enumerated.");
            StringAssert.StartsWith(volume.Fingerprint, "mac-network-volume:");
            StringAssert.StartsWith(volume.PhysicalDeviceFingerprint!, "mac-network-share:");
            Assert.IsFalse(volume.Fingerprint.Contains('@'),
                "Credentials must never enter the fingerprint: " + volume.Fingerprint);
            Assert.IsFalse(volume.PhysicalDeviceFingerprint!.Contains('@'),
                "Credentials must never enter the physical fingerprint: " + volume.PhysicalDeviceFingerprint);
            Assert.IsFalse(volume.IsSystem);
        }
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void NetworkDestination_CaptureUsesShareIdentityNotRootVolume()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Network-volume capture is macOS-specific.");
            return;
        }

        var provider = new PlatformStorageVolumeProvider();
        var mount = MacStorageIdentityReader.EnumerateMounts()
            .FirstOrDefault(m => MacNetworkVolumeIdentity.IsNetworkFileSystemType(m.FileSystemType)
                && m.MountPoint.StartsWith("/Volumes/", StringComparison.Ordinal));
        if (mount is null)
        {
            Assert.Inconclusive("No network filesystem is mounted below /Volumes on this machine.");
            return;
        }

        var tracker = new StorageSessionTracker(provider);
        var destination = Path.Combine(mount.MountPoint, "Photos");
        if (!Directory.Exists(destination)) destination = mount.MountPoint;

        var networkIdentity = tracker.Capture(destination);
        var rootIdentity = tracker.Capture("/");

        Assert.IsNotNull(networkIdentity, $"Capture for {destination} must succeed.");
        Assert.AreEqual(PathSafety.Normalize(mount.MountPoint), networkIdentity.RootPath);
        StringAssert.StartsWith(networkIdentity.PhysicalDeviceFingerprint, "mac-network-share:");
        Assert.IsNotNull(rootIdentity);
        Assert.AreNotEqual(rootIdentity.Fingerprint, networkIdentity.Fingerprint,
            "The network share must not inherit the internal root volume identity.");
        Assert.AreNotEqual(rootIdentity.PhysicalDeviceFingerprint, networkIdentity.PhysicalDeviceFingerprint,
            "A network share must never share the SD/system physical-device fingerprint.");
    }

    [TestMethod]
    public void NetworkVolumeUnmounted_SessionIsInvalidated()
    {
        var temp = CreateTemporaryDirectoryHandle();
        try
        {
            var root = Path.Combine(temp, "nas-mount");
            var provider = new MutableNetworkProvider(root);
            var tracker = new StorageSessionTracker(provider);

            var identity = tracker.Capture(root);
            Assert.IsNotNull(identity);

            provider.Mounted = false;
            tracker.Refresh();

            Assert.IsFalse(tracker.Matches(identity, root),
                "Unmounting the share must invalidate the session (destination-removal detection).");

            provider.Mounted = true;
            tracker.Refresh();

            var remounted = tracker.Capture(root);
            Assert.IsNotNull(remounted);
            Assert.AreNotEqual(identity.SessionId, remounted.SessionId,
                "A remount must create a fresh session even with the identical share fingerprint.");
        }
        finally
        {
            Directory.Delete(temp, recursive: true);
        }
    }

    private sealed class MutableNetworkProvider : IStorageVolumeProvider
    {
        private readonly string _root;

        public MutableNetworkProvider(string root)
        {
            _root = PathSafety.Normalize(root);
        }

        public bool Mounted { get; set; } = true;
        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            if (!Mounted) return [];
            return [new MountedVolumeInfo(
                _root,
                "mac-network-volume:smbfs:server/share",
                false,
                false,
                "mac-network-share:smbfs:server/share")];
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path) =>
            GetMountedVolumes()
                .Where(volume => PathSafety.IsSameOrDescendant(path, volume.RootPath, PathComparison))
                .OrderByDescending(volume => volume.RootPath.Length)
                .FirstOrDefault();
    }

    private static string CreateTemporaryDirectoryHandle()
    {
        var path = Path.Combine(Path.GetTempPath(), "PhotoOrganizer-AppTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(path);
        return path;
    }

    private static string GetSystemVolumePath() => OperatingSystem.IsWindows()
        ? Path.GetPathRoot(Environment.SystemDirectory)!
        : "/";

    private static string CreateTemporaryDirectory()
    {
        var path = Path.Combine(Path.GetTempPath(), "PhotoOrganizer-AppTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(path);
        return path;
    }
}
