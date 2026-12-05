using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class StorageIdentityTests
{
    [TestMethod]
    public void Capture_MatchesWithinSameMountSession()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, "volume-a");
        var tracker = new StorageSessionTracker(provider);

        var snapshot = tracker.Capture(temp.Path);

        Assert.IsNotNull(snapshot);
        Assert.IsTrue(tracker.Matches(snapshot, temp.Path));
        Assert.AreEqual("physical-a", snapshot.PhysicalDeviceFingerprint);
    }

    [TestMethod]
    public void Capture_UsesOneMountedSnapshotAndDoesNotResolveAgain()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, "volume-a");
        var tracker = new StorageSessionTracker(provider);

        var snapshot = tracker.Capture(Path.Combine(temp.Path, "future", "destination"));

        Assert.IsNotNull(snapshot);
        Assert.AreEqual(1, provider.GetMountedVolumesCallCount);
        Assert.AreEqual(0, provider.ResolveVolumeForPathCallCount);

        Assert.IsTrue(tracker.Matches(snapshot, temp.Path));
        Assert.AreEqual(2, provider.GetMountedVolumesCallCount,
            "Matches should perform one fresh mounted-volume snapshot, not two enumerations.");
        Assert.AreEqual(0, provider.ResolveVolumeForPathCallCount);
    }

    [TestMethod]
    public void MatchesPair_UsesOneMountedSnapshotForBothPaths()
    {
        using var temp = new TempDirectory();
        var sourceRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var provider = new PairProvider(sourceRoot, destinationRoot);
        var tracker = new StorageSessionTracker(provider);
        var sourceIdentity = tracker.Capture(sourceRoot)!;
        var destinationIdentity = tracker.Capture(destinationRoot)!;
        var callsBeforePair = provider.GetMountedVolumesCallCount;

        Assert.IsTrue(tracker.MatchesPair(
            sourceIdentity,
            sourceRoot,
            destinationIdentity,
            destinationRoot));
        Assert.AreEqual(callsBeforePair + 1, provider.GetMountedVolumesCallCount);
        Assert.AreEqual(0, provider.ResolveVolumeForPathCallCount);
    }

    [TestMethod]
    public void MatchesPair_ReturnsFalseWhenOneVolumeIsReplaced()
    {
        using var temp = new TempDirectory();
        var sourceRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var provider = new PairProvider(sourceRoot, destinationRoot);
        var tracker = new StorageSessionTracker(provider);
        var sourceIdentity = tracker.Capture(sourceRoot)!;
        var destinationIdentity = tracker.Capture(destinationRoot)!;
        var callsBeforePair = provider.GetMountedVolumesCallCount;

        provider.DestinationFingerprint = "destination-replacement";

        Assert.IsFalse(tracker.MatchesPair(
            sourceIdentity,
            sourceRoot,
            destinationIdentity,
            destinationRoot));
        Assert.AreEqual(callsBeforePair + 1, provider.GetMountedVolumesCallCount);
    }

    [TestMethod]
    public void MatchesPair_ReturnsFalseForInvalidPathWithoutResolvingIt()
    {
        using var temp = new TempDirectory();
        var sourceRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "source")).FullName;
        var destinationRoot = Directory.CreateDirectory(Path.Combine(temp.Path, "destination")).FullName;
        var provider = new PairProvider(sourceRoot, destinationRoot);
        var tracker = new StorageSessionTracker(provider);
        var sourceIdentity = tracker.Capture(sourceRoot)!;
        var destinationIdentity = tracker.Capture(destinationRoot)!;
        var callsBeforePair = provider.GetMountedVolumesCallCount;

        Assert.IsFalse(tracker.MatchesPair(
            sourceIdentity,
            string.Empty,
            destinationIdentity,
            destinationRoot));
        Assert.AreEqual(callsBeforePair, provider.GetMountedVolumesCallCount);
    }

    [TestMethod]
    public void RemovalAndReinsert_InvalidatesOldSessionEvenForSameFingerprint()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, "volume-a");
        var tracker = new StorageSessionTracker(provider);
        var snapshot = tracker.Capture(temp.Path)!;

        provider.Mounted = false;
        tracker.Refresh();
        provider.Mounted = true;
        tracker.Refresh();

        Assert.IsFalse(tracker.Matches(snapshot, temp.Path));
        var replacement = tracker.Capture(temp.Path);
        Assert.IsNotNull(replacement);
        Assert.AreNotEqual(snapshot.SessionId, replacement.SessionId);
    }

    [TestMethod]
    public void SamePathDifferentVolume_InvalidatesOldSession()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, "volume-a");
        var tracker = new StorageSessionTracker(provider);
        var snapshot = tracker.Capture(temp.Path)!;

        provider.Fingerprint = "volume-b";
        tracker.Refresh();

        Assert.IsFalse(tracker.Matches(snapshot, temp.Path));
    }

    [TestMethod]
    public void SameVolumeFingerprintDifferentPhysicalDevice_InvalidatesOldSession()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, "volume-a", physicalDeviceFingerprint: "physical-a");
        var tracker = new StorageSessionTracker(provider);
        var snapshot = tracker.Capture(temp.Path)!;

        provider.PhysicalDeviceFingerprint = "physical-b";
        tracker.Refresh();

        Assert.IsFalse(tracker.Matches(snapshot, temp.Path));
        var replacement = tracker.Capture(temp.Path);
        Assert.IsNotNull(replacement);
        Assert.AreNotEqual(snapshot.SessionId, replacement.SessionId);
        Assert.AreEqual("physical-b", replacement.PhysicalDeviceFingerprint);
    }

    [TestMethod]
    public void MissingFingerprint_FailsClosed()
    {
        using var temp = new TempDirectory();
        var provider = new FakeProvider(temp.Path, string.Empty);
        var tracker = new StorageSessionTracker(provider);

        Assert.IsNull(tracker.Capture(temp.Path));
    }

    [TestMethod]
    public void NestedDcimSelection_ExpandsToMountedCardRoot()
    {
        using var temp = new TempDirectory();
        var nested = Path.Combine(temp.Path, "DCIM", "100NIKON");
        Directory.CreateDirectory(nested);
        var provider = new FakeProvider(temp.Path, "volume-a", isRemovable: true);
        var resolver = new CameraCardRootResolver(provider);

        Assert.AreEqual(PathSafety.Normalize(temp.Path), resolver.Resolve(nested));
    }

    [TestMethod]
    public void PrivateCameraStructure_IsAccepted()
    {
        using var temp = new TempDirectory();
        var nested = Path.Combine(temp.Path, "PRIVATE", "AVCHD");
        Directory.CreateDirectory(nested);
        var provider = new FakeProvider(temp.Path, "volume-a", isRemovable: true);
        var resolver = new CameraCardRootResolver(provider);

        Assert.AreEqual(PathSafety.Normalize(temp.Path), resolver.Resolve(nested));
    }

    [TestMethod]
    public void ArbitraryMountedFolderWithoutCameraStructure_IsRejected()
    {
        using var temp = new TempDirectory();
        var child = Path.Combine(temp.Path, "Pictures");
        Directory.CreateDirectory(child);
        var provider = new FakeProvider(temp.Path, "volume-a", isRemovable: true);
        var resolver = new CameraCardRootResolver(provider);

        Assert.IsNull(resolver.Resolve(child));
    }

    [TestMethod]
    public void SystemVolume_IsRejectedEvenWhenItContainsDcim()
    {
        using var temp = new TempDirectory();
        Directory.CreateDirectory(Path.Combine(temp.Path, "DCIM"));
        var provider = new FakeProvider(temp.Path, "system", isSystem: true);
        var resolver = new CameraCardRootResolver(provider);

        Assert.IsNull(resolver.Resolve(temp.Path));
    }


    [TestMethod]
    public void Capture_PathUnderVolumesResolvingToRoot_FailsClosed()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("The /Volumes misattribution guard is macOS-specific.");
            return;
        }

        using var temp = new TempDirectory();
        var provider = new FakeProvider("/", "root-volume");
        var tracker = new StorageSessionTracker(provider);

        // A path below an unmounted /Volumes entry must not inherit the identity
        // of the internal root volume. Before the guard this resolved to "/".
        Assert.IsNull(tracker.Capture($"/Volumes/PhotoOrganizer-unmounted-{Guid.NewGuid():N}/Photos"));
        Assert.IsNotNull(tracker.Capture("/"),
            "The root volume itself must still resolve to its own identity.");
    }

    [TestMethod]
    public void Capture_PathUnderMountedVolumesEntry_ResolvesToThatVolume()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("The /Volumes misattribution guard is macOS-specific.");
            return;
        }

        using var temp = new TempDirectory();
        var provider = new PairVolumeProvider(
            "/",
            "root-volume",
            "/Volumes/PhotoOrganizerTestCard",
            "card-volume");
        var tracker = new StorageSessionTracker(provider);

        var identity = tracker.Capture("/Volumes/PhotoOrganizerTestCard/DCIM");

        Assert.IsNotNull(identity);
        Assert.AreEqual("/Volumes/PhotoOrganizerTestCard", identity.RootPath);
        Assert.AreEqual("card-volume", identity.Fingerprint);
    }

    [TestMethod]
    public void MatchesPair_PathUnderUnmountedVolumesEntry_FailsClosed()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("The /Volumes misattribution guard is macOS-specific.");
            return;
        }

        using var temp = new TempDirectory();
        var provider = new FakeProvider("/", "root-volume");
        var tracker = new StorageSessionTracker(provider);
        var rootIdentity = tracker.Capture("/")!;
        var unmounted = $"/Volumes/PhotoOrganizer-unmounted-{Guid.NewGuid():N}/Photos";

        Assert.IsFalse(tracker.MatchesPair(rootIdentity, "/", rootIdentity, unmounted));
        Assert.IsTrue(tracker.MatchesPair(rootIdentity, "/", rootIdentity, "/"),
            "Legitimate root paths must not be rejected by the guard.");
    }


    [TestMethod]
    public void Capture_NetworkSharePathWithDifferentCase_ResolvesToShare()
    {
        if (!OperatingSystem.IsMacOS())
        {
            Assert.Inconclusive("Case-folded network-share resolution is macOS-specific.");
            return;
        }

        using var temp = new TempDirectory();
        // The kernel mount point keeps the case used at mount time (/Volumes/home),
        // but a case-insensitive network filesystem resolves /Volumes/Home to the
        // same share. Resolution must follow filesystem semantics, not byte equality.
        var provider = new PairVolumeProvider(
            "/",
            "root-volume",
            "/Volumes/home",
            "mac-network-volume:smbfs:nas.local/home",
            "mac-network-share:smbfs:nas.local/home");
        var tracker = new StorageSessionTracker(provider);

        var identity = tracker.Capture("/Volumes/Home/Photos/2026");

        Assert.IsNotNull(identity, "The case-insensitive share path must resolve to the network volume.");
        Assert.AreEqual("/Volumes/home", identity.RootPath);
        Assert.AreEqual("mac-network-volume:smbfs:nas.local/home", identity.Fingerprint);
        Assert.AreEqual("mac-network-share:smbfs:nas.local/home", identity.PhysicalDeviceFingerprint);
    }

    private sealed class FakeProvider : IStorageVolumeProvider
    {
        private readonly string _root;
        private readonly bool _isRemovable;
        private readonly bool _isSystem;

        public FakeProvider(
            string root,
            string fingerprint,
            bool isRemovable = false,
            bool isSystem = false,
            string? physicalDeviceFingerprint = "physical-a")
        {
            _root = PathSafety.Normalize(root);
            Fingerprint = fingerprint;
            PhysicalDeviceFingerprint = physicalDeviceFingerprint;
            _isRemovable = isRemovable;
            _isSystem = isSystem;
        }

        public bool Mounted { get; set; } = true;
        public string Fingerprint { get; set; }
        public string? PhysicalDeviceFingerprint { get; set; }
        public int GetMountedVolumesCallCount { get; private set; }
        public int ResolveVolumeForPathCallCount { get; private set; }
        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            GetMountedVolumesCallCount++;
            if (!Mounted) return [];
            return [new MountedVolumeInfo(
                _root,
                Fingerprint,
                _isRemovable,
                _isSystem,
                PhysicalDeviceFingerprint)];
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            ResolveVolumeForPathCallCount++;
            if (!Mounted || string.IsNullOrWhiteSpace(Fingerprint)) return null;
            if (!PathSafety.IsSameOrDescendant(path, _root, PathComparison)) return null;
            return new MountedVolumeInfo(
                _root,
                Fingerprint,
                _isRemovable,
                _isSystem,
                PhysicalDeviceFingerprint);
        }
    }

    private sealed class PairProvider : IStorageVolumeProvider
    {
        private readonly string _sourceRoot;
        private readonly string _destinationRoot;

        public PairProvider(string sourceRoot, string destinationRoot)
        {
            _sourceRoot = PathSafety.Normalize(sourceRoot);
            _destinationRoot = PathSafety.Normalize(destinationRoot);
        }

        public string SourceFingerprint { get; set; } = "source-volume";
        public string DestinationFingerprint { get; set; } = "destination-volume";
        public int GetMountedVolumesCallCount { get; private set; }
        public int ResolveVolumeForPathCallCount { get; private set; }
        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            GetMountedVolumesCallCount++;
            return [
                new MountedVolumeInfo(_sourceRoot, SourceFingerprint, true, false, "source-device"),
                new MountedVolumeInfo(_destinationRoot, DestinationFingerprint, false, false, "destination-device")
            ];
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            ResolveVolumeForPathCallCount++;
            return GetMountedVolumes()
                .Where(volume => PathSafety.IsSameOrDescendant(path, volume.RootPath, PathComparison))
                .OrderByDescending(volume => volume.RootPath.Length)
                .FirstOrDefault();
        }
    }


    private sealed class PairVolumeProvider : IStorageVolumeProvider
    {
        private readonly string _firstRoot;
        private readonly string _firstFingerprint;
        private readonly string _secondRoot;
        private readonly string _secondFingerprint;

        private readonly string? _secondPhysical;

        public PairVolumeProvider(string firstRoot, string firstFingerprint, string secondRoot, string secondFingerprint)
            : this(firstRoot, firstFingerprint, secondRoot, secondFingerprint, "physical-card")
        {
        }

        public PairVolumeProvider(string firstRoot, string firstFingerprint, string secondRoot, string secondFingerprint, string? secondPhysical)
        {
            _firstRoot = firstRoot;
            _firstFingerprint = firstFingerprint;
            _secondRoot = secondRoot;
            _secondFingerprint = secondFingerprint;
            _secondPhysical = secondPhysical;
        }

        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() =>
        [
            new MountedVolumeInfo(_firstRoot, _firstFingerprint, false, true, "physical-root"),
            new MountedVolumeInfo(_secondRoot, _secondFingerprint, true, false, _secondPhysical)
        ];

        public MountedVolumeInfo? ResolveVolumeForPath(string path) =>
            GetMountedVolumes()
                .Where(volume => PathSafety.IsSameOrDescendant(path, volume.RootPath, PathComparison))
                .OrderByDescending(volume => volume.RootPath.Length)
                .FirstOrDefault();
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"PhotoOrganizerStorageTests-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
