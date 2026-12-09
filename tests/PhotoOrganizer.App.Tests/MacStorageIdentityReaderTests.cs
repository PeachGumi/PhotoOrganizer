using System.Runtime.InteropServices;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class MacStorageIdentityReaderTests
{
    [TestMethod]
    public void NativeIdentity_MatchesFreshDiskutilIdentity()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Disk Arbitration requires macOS.");
            return;
        }
        var output = BoundedProcessRunner.Run("/usr/sbin/diskutil", ["info", "-plist", "/"], TimeSpan.FromSeconds(5));
        Assert.IsNotNull(output);
        Assert.AreEqual(0, output.ExitCode);
        var expected = MacDiskutilInfoParser.Parse(output.StandardOutput);
        Assert.IsNotNull(expected);
        var properties = XDocument.Parse(output.StandardOutput).Root!.Element("dict")!;
        var stores = properties.Elements("key")
            .FirstOrDefault(key => key.Value == "APFSPhysicalStores")?
            .ElementsAfterSelf().FirstOrDefault()?.Elements("dict").ToArray();
        if (stores is { Length: > 0 })
        {
            if (stores.Length != 1)
            {
                Assert.IsNull(MacStorageIdentityReader.Read("/"),
                    "A volume backed by multiple APFS physical stores must fail closed.");
                return;
            }
            var store = stores[0].Elements("key").Single(key => key.Value == "APFSPhysicalStore")
                .ElementsAfterSelf().First().Value;
            var physicalOutput = BoundedProcessRunner.Run("/usr/sbin/diskutil", ["info", "-plist", store], TimeSpan.FromSeconds(5));
            Assert.IsNotNull(physicalOutput);
            Assert.AreEqual(0, physicalOutput.ExitCode);
            var physical = MacDiskutilInfoParser.Parse(physicalOutput.StandardOutput);
            Assert.IsNotNull(physical);
            expected = expected with { PhysicalDeviceFingerprint = physical.PhysicalDeviceFingerprint };
        }
        for (var index = 0; index < 3; index++)
        {
            Assert.AreEqual(expected, MacStorageIdentityReader.Read("/"));
        }
    }

    [TestMethod]
    public void NetworkIdentity_SmbAuthorityStripsUserinfo()
    {
        var identity = MacNetworkVolumeIdentity.Create("smbfs", "//photo-user@nas.local/home");

        Assert.IsNotNull(identity);
        StringAssert.StartsWith(identity.VolumeFingerprint, "mac-network-volume:");
        StringAssert.StartsWith(identity.PhysicalDeviceFingerprint, "mac-network-share:");
        Assert.IsFalse(identity.VolumeFingerprint.Contains('@'), "Credentials must never enter an identity: " + identity.VolumeFingerprint);
        Assert.IsFalse(identity.VolumeFingerprint.Contains("photo-user", StringComparison.OrdinalIgnoreCase),
            "The account name must never enter an identity: " + identity.VolumeFingerprint);
        StringAssert.Contains(identity.VolumeFingerprint, "nas.local/home");
        Assert.AreNotEqual(identity.VolumeFingerprint, identity.PhysicalDeviceFingerprint);
    }

    [TestMethod]
    public void NetworkIdentity_SameShareDifferentUser_ProducesSameIdentity()
    {
        var first = MacNetworkVolumeIdentity.Create("smbfs", "//alice@nas.local/home");
        var second = MacNetworkVolumeIdentity.Create("smbfs", "//bob@nas.local/home");

        Assert.IsNotNull(first);
        Assert.AreEqual(first, second, "The share identity must not depend on the mounting account.");
    }

    [TestMethod]
    public void NetworkIdentity_ServerCaseIsFoldedButShareCaseIsPreserved()
    {
        var lower = MacNetworkVolumeIdentity.Create("smbfs", "//NAS.home.arpa/Data");
        var upper = MacNetworkVolumeIdentity.Create("smbfs", "//nas.HOME.ARPA/Data");
        var otherShareCase = MacNetworkVolumeIdentity.Create("smbfs", "//nas.home.arpa/data");

        Assert.IsNotNull(lower);
        Assert.AreEqual(lower, upper);
        Assert.AreNotEqual(lower, otherShareCase);
    }

    [TestMethod]
    public void NetworkIdentity_NfsStyleIsNormalized()
    {
        var identity = MacNetworkVolumeIdentity.Create("nfs", "NAS.home.arpa:/exports/photos");

        Assert.IsNotNull(identity);
        Assert.IsFalse(identity.VolumeFingerprint.Contains('@'));
        StringAssert.Contains(identity.VolumeFingerprint, "nfs:nas.home.arpa:/exports/photos");
    }

    [TestMethod]
    public void NetworkIdentity_WebdavUrlStripsUserinfo()
    {
        var identity = MacNetworkVolumeIdentity.Create("webdav", "https://user@nas.example.com/photos");

        Assert.IsNotNull(identity);
        Assert.IsFalse(identity.VolumeFingerprint.Contains('@'));
        Assert.IsFalse(identity.VolumeFingerprint.Contains("user@"));
        StringAssert.Contains(identity.VolumeFingerprint, "webdav:nas.example.com/photos");
    }

    [TestMethod]
    public void NetworkIdentity_SmbFingerprintNeverCollidesWithPhysicalDisk()
    {
        var identity = MacNetworkVolumeIdentity.Create("smbfs", "//user@server/share");

        Assert.IsNotNull(identity);
        // The destination gate blocks destinations sharing the card's physical
        // device fingerprint. Share identities must always pass that comparison
        // against every real device identity shape.
        Assert.IsFalse(identity.PhysicalDeviceFingerprint.StartsWith("mac-whole-disk:", StringComparison.Ordinal));
        Assert.IsFalse(identity.PhysicalDeviceFingerprint.StartsWith("windows-physical-disk:", StringComparison.Ordinal));
    }

    [TestMethod]
    public void NetworkIdentity_RejectsEmptyOrAuthoritylessSources()
    {
        Assert.IsNull(MacNetworkVolumeIdentity.Create("smbfs", ""));
        Assert.IsNull(MacNetworkVolumeIdentity.Create("smbfs", "  "));
        Assert.IsNull(MacNetworkVolumeIdentity.Create("smbfs", "//"));
        Assert.IsNull(MacNetworkVolumeIdentity.Create("smbfs", "//@/"));
        Assert.IsNull(MacNetworkVolumeIdentity.Create("smbfs", null));
    }

    [TestMethod]
    public void NetworkIdentity_IsNetworkFileSystemTypeMatchesAllowlist()
    {
        Assert.IsTrue(MacNetworkVolumeIdentity.IsNetworkFileSystemType("smbfs"));
        Assert.IsTrue(MacNetworkVolumeIdentity.IsNetworkFileSystemType("nfs"));
        Assert.IsTrue(MacNetworkVolumeIdentity.IsNetworkFileSystemType("afpfs"));
        Assert.IsTrue(MacNetworkVolumeIdentity.IsNetworkFileSystemType("webdav"));
        Assert.IsFalse(MacNetworkVolumeIdentity.IsNetworkFileSystemType("apfs"));
        Assert.IsFalse(MacNetworkVolumeIdentity.IsNetworkFileSystemType("hfs"));
        Assert.IsFalse(MacNetworkVolumeIdentity.IsNetworkFileSystemType("exfat"));
        Assert.IsFalse(MacNetworkVolumeIdentity.IsNetworkFileSystemType(""));
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void MntNowait_MatchesSysMountHeaderValue()
    {
        // <sys/mount.h>: MNT_WAIT is 1 and MNT_NOWAIT is 2. Passing 1 would make
        // every enumeration sync each filesystem first and can block on an
        // unresponsive network server.
        Assert.AreEqual(2, MacStorageIdentityReader.GetfsstatFlags);
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void GetfsstatResolution_X64UsesInode64EntryPoint()
    {
        // The 64-bit-inode statfs layout exists on x86_64 libSystem only as
        // getfsstat$INODE64; the unversioned x86_64 symbol writes the legacy
        // smaller struct, so x64 must never resolve to the plain entry point.
        var x64 = MacStorageIdentityReader.ResolveGetfsstat(Architecture.X64);
        var plain = MacStorageIdentityReader.ResolveGetfsstat(Architecture.Arm64);

        Assert.AreNotSame(plain, x64);
        Assert.AreSame(x64, MacStorageIdentityReader.ResolveGetfsstat(Architecture.X64),
            "The resolution must be deterministic for a given architecture.");
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void GetfsstatResolution_Arm64UsesUnversionedEntryPoint()
    {
        // arm64 libSystem has no getfsstat$INODE64 symbol at all, so any
        // non-x64 architecture must resolve to the plain getfsstat entry point.
        var arm64 = MacStorageIdentityReader.ResolveGetfsstat(Architecture.Arm64);

        Assert.AreSame(arm64, MacStorageIdentityReader.ResolveGetfsstat(Architecture.X86),
            "Non-x64 architectures share the single modern unversioned getfsstat.");
        Assert.AreSame(arm64, MacStorageIdentityReader.ResolveGetfsstat(Architecture.Arm64),
            "The resolution must be deterministic for a given architecture.");
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void GetfsstatResolution_MatchesRunningProcessArchitecture()
    {
        // Rosetta-translated processes report X64 and therefore must keep using
        // the $INODE64 entry point their libSystem provides; only a native arm64
        // process may use the unversioned symbol.
        var resolved = MacStorageIdentityReader.ResolveGetfsstat(RuntimeInformation.ProcessArchitecture);

        if (RuntimeInformation.ProcessArchitecture == Architecture.X64)
        {
            Assert.AreSame(MacStorageIdentityReader.ResolveGetfsstat(Architecture.X64), resolved);
        }
        else
        {
            Assert.AreSame(MacStorageIdentityReader.ResolveGetfsstat(Architecture.Arm64), resolved);
        }
    }

    [System.Runtime.Versioning.SupportedOSPlatform("macos")]
    [TestMethod]
    public void MountEnumeration_ContainsRootAndCurrentlyMountedNetworkShares()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("getfsstat enumeration requires macOS.");
            return;
        }

        var mounts = MacStorageIdentityReader.EnumerateMounts();

        Assert.IsTrue(mounts.Count > 0);
        Assert.IsTrue(mounts.Any(m => m.MountPoint == "/" && m.FileSystemType == "apfs"),
            "The root APFS mount must be enumerated: " + string.Join(";", mounts.Select(m => m.MountPoint)));
        foreach (var mount in mounts)
        {
            Assert.IsFalse(string.IsNullOrWhiteSpace(mount.MountPoint));
            Assert.IsFalse(string.IsNullOrWhiteSpace(mount.FileSystemType));
        }
    }

    [TestMethod]
    public void MissingMount_DoesNotManufactureIdentity()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Disk Arbitration requires macOS.");
            return;
        }
        Assert.IsNull(MacStorageIdentityReader.Read($"/Volumes/PhotoOrganizer-missing-{Guid.NewGuid():N}"));
    }

    [TestMethod]
    public void FileBackedDiskImage_CannotProvePhysicalIndependence()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Disk images require macOS.");
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "PhotoOrganizer-Identity-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        var image = Path.Combine(directory, "test.dmg");
        var mount = Path.Combine(directory, "mount");
        Directory.CreateDirectory(mount);
        var attached = false;
        try
        {
            var create = BoundedProcessRunner.Run("/usr/bin/hdiutil",
                ["create", "-size", "16m", "-fs", "HFS+", "-volname", "PhotoOrganizer-Identity-Test", image], TimeSpan.FromSeconds(30));
            Assert.IsNotNull(create);
            Assert.AreEqual(0, create.ExitCode, create.StandardError);
            var attach = BoundedProcessRunner.Run("/usr/bin/hdiutil",
                ["attach", "-nobrowse", "-mountpoint", mount, image], TimeSpan.FromSeconds(30));
            Assert.IsNotNull(attach);
            Assert.AreEqual(0, attach.ExitCode, attach.StandardError);
            attached = true;

            var identity = MacStorageIdentityReader.Read(mount);
            Assert.IsNotNull(identity, "The test image should have a volume identity.");
            Assert.IsNull(identity.PhysicalDeviceFingerprint,
                "A file-backed image must not count as an independent physical storage device.");
        }
        finally
        {
            if (attached)
            {
                for (var attempt = 0; attempt < 3 && attached; attempt++)
                {
                    var detach = BoundedProcessRunner.Run("/usr/bin/hdiutil", ["detach", mount], TimeSpan.FromSeconds(30));
                    attached = detach?.ExitCode != 0;
                }
            }
            // Never recursively clean up a directory that may still be mounted.
            if (!attached) Directory.Delete(directory, recursive: true);
        }
    }
}
