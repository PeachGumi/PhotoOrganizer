using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class CameraImportTests
{
    private static readonly DateTimeOffset BaseTime = new(2026, 1, 2, 10, 0, 0, TimeSpan.Zero);

    // ---------------------------------------------------------------- key tests

    [TestMethod]
    public void CameraItemKey_IsDeterministicForIdenticalInputs()
    {
        var item = new CameraItem("id1", "DCIM/100RICOH/R0000001.JPG", "R0000001.JPG", 1234, BaseTime, BaseTime.AddHours(1));

        var first = CameraItemKey.For("sn:ABC", item);
        var second = CameraItemKey.For("sn:ABC", item);

        Assert.AreEqual(first, second);
    }

    [TestMethod]
    public void CameraItemKey_DiffersForDeviceSizeAndTimestamps()
    {
        var item = new CameraItem("id1", "DCIM/R0000001.JPG", "R0000001.JPG", 1234, BaseTime, BaseTime);

        var baseline = CameraItemKey.For("sn:ABC", item);
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:XYZ", item));
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:ABC", item with { Size = 1235 }));
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:ABC", item with { Created = BaseTime.AddSeconds(1) }));
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:ABC", item with { Modified = BaseTime.AddSeconds(1) }));
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:ABC", item with { Created = null }));
        Assert.AreNotEqual(baseline, CameraItemKey.For("sn:ABC", item with { RelativePath = "DCIM/R0000002.JPG" }));
    }

    [TestMethod]
    public void CameraItemKey_NormalizesBackslashesAndLeadingSlashButPreservesCase()
    {
        var item = new CameraItem("id1", "DCIM/100/A.JPG", "A.JPG", 100, null, null);
        var backslashes = item with { RelativePath = "DCIM\\100\\A.JPG" };
        var leadingSlash = item with { RelativePath = "/DCIM/100/A.JPG" };

        Assert.AreEqual(CameraItemKey.For("sn:X", item), CameraItemKey.For("sn:X", backslashes));
        Assert.AreEqual(CameraItemKey.For("sn:X", item), CameraItemKey.For("sn:X", leadingSlash));
        Assert.AreNotEqual(
            CameraItemKey.For("sn:X", item),
            CameraItemKey.For("sn:X", item with { RelativePath = "dcim/100/a.jpg" }));
    }

    [TestMethod]
    public void CameraItemKey_TruncatesTimestampsToWholeUtcSeconds()
    {
        var item = new CameraItem("id1", "A.JPG", "A.JPG", 100, BaseTime, BaseTime);
        var subSecond = item with { Created = BaseTime.AddMilliseconds(500), Modified = BaseTime.AddMilliseconds(999) };

        Assert.AreEqual(CameraItemKey.For("sn:X", item), CameraItemKey.For("sn:X", subSecond));
    }

    [TestMethod]
    public void DeviceKey_PrefersSerialThenPersistentIdThenName()
    {
        Assert.AreEqual("sn:SERIAL", CameraItemKey.DeviceKey("SERIAL", "PID", "Camera"));
        Assert.AreEqual("pid:PID", CameraItemKey.DeviceKey(null, "PID", "Camera"));
        Assert.AreEqual("pid:PID", CameraItemKey.DeviceKey("", "PID", "Camera"));
        Assert.AreEqual("name:Camera", CameraItemKey.DeviceKey(null, null, "Camera"));
        Assert.AreEqual("name:Camera", CameraItemKey.DeviceKey(" ", " ", "Camera"));
    }

    // ---------------------------------------------------------------- ledger

    [TestMethod]
    public void Ledger_IgnoresNullAndEmptyKeysAndIsOrdinal()
    {
        var ledger = new CameraImportLedger(["a"]);
        ledger.Add("a");
        ledger.Add(null!);
        ledger.Add("");
        ledger.Add("A");

        Assert.IsTrue(ledger.Contains("a"));
        Assert.IsTrue(ledger.Contains("A"), "Ordinal comparison must treat case as distinct.");
        Assert.IsFalse(ledger.Contains("b"));
        Assert.IsFalse(ledger.Contains(null!));
        Assert.AreEqual(2, ledger.Keys.Count);
    }

    // ---------------------------------------------------------------- planner filtering

    [TestMethod]
    public void Plan_SkipsUnsupportedZeroLengthAndLedgeredItems()
    {
        using var env = PlannerEnvironment.Create();
        var ledger = new CameraImportLedger();
        var ledgered = new CameraItem("l", "DCIM/ledgered.jpg", "ledgered.jpg", 100, BaseTime, BaseTime);
        ledger.Add(CameraItemKey.For("sn:X", ledgered));
        var items = new List<CameraItem>
        {
            new("u", "DCIM/notes.txt", "notes.txt", 100, BaseTime, BaseTime),       // unsupported
            new("z", "DCIM/zero.jpg", "zero.jpg", 0, BaseTime, BaseTime),           // zero length
            new("n", "DCIM/negative.jpg", "negative.jpg", -5, BaseTime, BaseTime),  // negative length
            ledgered,                                                                // already imported
            new("ok", "DCIM/good.jpg", "good.jpg", 100, BaseTime, BaseTime),
        };
        var planner = new CameraImportPlanner(new MediaClassifier());

        var plan = planner.Plan(env.StagingRoot, "sn:X", items, ledger);

        Assert.AreEqual(1, plan.SkippedUnsupported);
        Assert.AreEqual(1, plan.SkippedAlreadyImported);
        Assert.AreEqual(1, plan.Batches.Count);
        var planned = plan.Batches.SelectMany(b => b.Items).ToArray();
        Assert.AreEqual(1, planned.Length);
        Assert.AreEqual("good.jpg", planned[0].Item.Name);
        Assert.IsTrue(plan.Warnings.Count >= 2, "Zero and negative size items must each produce a warning.");
        Assert.IsTrue(plan.Warnings.Any(w => w.Contains("zero.jpg")));
        Assert.IsTrue(plan.Warnings.Any(w => w.Contains("negative.jpg")));
    }

    // ---------------------------------------------------------------- planner sorting and batching

    [TestMethod]
    public void Plan_SortsByCreatedThenPathAndSplitsBatchesByBytes()
    {
        using var env = PlannerEnvironment.Create();
        var t0 = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero);
        var items = new List<CameraItem>
        {
            new("c", "DCIM/c.jpg", "c.jpg", 100, t0.AddHours(2), null),
            new("a", "DCIM/a.jpg", "a.jpg", 100, t0, null),
            new("b", "DCIM/b.jpg", "b.jpg", 100, t0, null),   // same timestamp as a: path decides
            new("m", "DCIM/m.jpg", "m.jpg", 100, null, t0.AddHours(1)), // falls back to modified
            new("x", "DCIM/x.jpg", "x.jpg", 100, null, null), // no timestamps at all
            new("y", "DCIM/y.jpg", "y.jpg", 100, null, null),
        };
        var planner = new CameraImportPlanner(new MediaClassifier(), maxBatchBytes: 250);

        var plan = planner.Plan(env.StagingRoot, "sn:X", items, new CameraImportLedger());

        var ordered = plan.Batches.SelectMany(b => b.Items).Select(i => i.Item.Name).ToArray();
        CollectionAssert.AreEqual(new[] { "a.jpg", "b.jpg", "m.jpg", "c.jpg", "x.jpg", "y.jpg" }, ordered);

        // 100 bytes per item, limit 250 -> at most 2 items per batch.
        Assert.IsTrue(plan.Batches.All(b => b.Items.Count <= 2));
        Assert.AreEqual(3, plan.Batches.Count);
        foreach (var batch in plan.Batches)
        {
            Assert.AreEqual(batch.Items.Sum(i => i.Item.Size), batch.TotalBytes);
        }
    }

    [TestMethod]
    public void Plan_OversizedSingleItemGetsItsOwnBatch()
    {
        using var env = PlannerEnvironment.Create();
        var items = new List<CameraItem>
        {
            new("small", "DCIM/small.jpg", "small.jpg", 10, BaseTime, null),
            new("huge", "DCIM/huge.jpg", "huge.jpg", 5000, BaseTime.AddMinutes(1), null),
            new("small2", "DCIM/small2.jpg", "small2.jpg", 10, BaseTime.AddMinutes(2), null),
        };
        var planner = new CameraImportPlanner(new MediaClassifier(), maxBatchBytes: 100);

        var plan = planner.Plan(env.StagingRoot, "sn:X", items, new CameraImportLedger());

        Assert.AreEqual(3, plan.Batches.Count);
        var hugeBatch = plan.Batches.Single(b => b.Items.Any(i => i.Item.Name == "huge.jpg"));
        Assert.AreEqual(1, hugeBatch.Items.Count);
        Assert.AreEqual(5000, hugeBatch.TotalBytes);
        Assert.IsTrue(plan.Batches.Where(b => b != hugeBatch).All(b => b.TotalBytes <= 100));
    }

    // ---------------------------------------------------------------- planner path safety

    [TestMethod]
    public void Plan_SanitizesDangerousPathComponentsAndStaysUnderRoot()
    {
        using var env = PlannerEnvironment.Create();
        var items = new List<CameraItem>
        {
            new("t", "../evil.jpg", "evil.jpg", 10, BaseTime, null),
            new("d", "DCIM/../../escape.jpg", "escape.jpg", 10, BaseTime, null),
            new("h", "DCIM/.hidden/photo.jpg", "photo.jpg", 10, BaseTime, null),
            new("p", "DCIM/.camera-partial-abc.jpg", ".camera-partial-abc.jpg", 10, BaseTime, null),
            new("e", "DCIM//double.jpg", "double.jpg", 10, BaseTime, null),
            new("c", "DCIM/co:l.jpg", "co:l.jpg", 10, BaseTime, null),
        };
        var planner = new CameraImportPlanner(new MediaClassifier());

        var plan = planner.Plan(env.StagingRoot, "sn:X", items, new CameraImportLedger());

        var planned = plan.Batches.SelectMany(b => b.Items).ToArray();
        Assert.AreEqual(items.Count, planned.Length);
        foreach (var item in planned)
        {
            Assert.IsTrue(
                PathSafety.IsSameOrDescendant(item.StagingPath, env.StagingRoot, StringComparison.Ordinal),
                $"Staging path escapes the root: {item.StagingPath}");
            var relative = Path.GetRelativePath(env.StagingRoot, item.StagingPath);
            foreach (var component in relative.Split(Path.DirectorySeparatorChar))
            {
                Assert.AreNotEqual("..", component);
                Assert.AreNotEqual(".", component);
                Assert.IsFalse(component.StartsWith('.'), $"Hidden component survived sanitization: {component}");
                Assert.IsFalse(component.Any(ch => ch < 0x20), "Control character survived sanitization.");
                Assert.IsFalse(component.Contains(':'));
            }
        }
    }

    [TestMethod]
    public void Plan_CaseInsensitiveCollisionsGetDeterministicNumericSuffixes()
    {
        using var env = PlannerEnvironment.Create();
        var items = new List<CameraItem>
        {
            new("1", "DCIM/PHOTO.jpg", "PHOTO.jpg", 10, BaseTime, null),
            new("2", "DCIM/photo.JPG", "photo.JPG", 10, BaseTime.AddMinutes(1), null),
            new("3", "DCIM/Photo.jpg", "Photo.jpg", 10, BaseTime.AddMinutes(2), null),
        };
        var planner = new CameraImportPlanner(new MediaClassifier());

        var plan = planner.Plan(env.StagingRoot, "sn:X", items, new CameraImportLedger());

        var names = plan.Batches.SelectMany(b => b.Items)
            .Select(i => Path.GetFileName(i.StagingPath))
            .ToArray();
        // Numeric suffixes derive from each item's own sanitized name; only the
        // collision decision is case-insensitive.
        CollectionAssert.AreEqual(new[] { "PHOTO.jpg", "photo_2.JPG", "Photo_3.jpg" }, names);
        Assert.AreEqual(3, names.Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    // ---------------------------------------------------------------- AlreadyStaged

    [TestMethod]
    public void Plan_AlreadyStagedOnlyWhenRegularFileLengthMatches()
    {
        using var env = PlannerEnvironment.Create();
        var item = new CameraItem("1", "DCIM/photo.jpg", "photo.jpg", 5, BaseTime, null);
        var planner = new CameraImportPlanner(new MediaClassifier());

        var firstPass = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());
        var planned = firstPass.Batches.SelectMany(b => b.Items).Single();
        Assert.IsFalse(planned.AlreadyStaged);

        Directory.CreateDirectory(Path.GetDirectoryName(planned.StagingPath)!);
        File.WriteAllBytes(planned.StagingPath, new byte[5]);

        var secondPass = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());
        Assert.IsTrue(secondPass.Batches.SelectMany(b => b.Items).Single().AlreadyStaged);
    }

    [TestMethod]
    public void Plan_LengthMismatchOnDiskWarnsAndAssignsAlternateName()
    {
        using var env = PlannerEnvironment.Create();
        var item = new CameraItem("1", "DCIM/photo.jpg", "photo.jpg", 5, BaseTime, null);
        var planner = new CameraImportPlanner(new MediaClassifier());

        var firstPass = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());
        var original = firstPass.Batches.SelectMany(b => b.Items).Single().StagingPath;
        Directory.CreateDirectory(Path.GetDirectoryName(original)!);
        File.WriteAllBytes(original, new byte[9]); // wrong length: do not trust or reuse

        var plan = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());

        var replanned = plan.Batches.SelectMany(b => b.Items).Single();
        Assert.IsFalse(replanned.AlreadyStaged);
        Assert.AreNotEqual(original, replanned.StagingPath);
        StringAssert.Contains(Path.GetFileName(replanned.StagingPath), "_2");
        Assert.IsTrue(plan.Warnings.Any(w => w.Contains("photo.jpg")), "Length mismatch must produce a warning.");
        Assert.AreEqual(9, new FileInfo(original).Length, "The mismatched file must not be touched.");
    }

    [TestMethod]
    public void Plan_SymlinkAtStagingPath_IsNeverTrustedAsAlreadyStaged()
    {
        using var env = PlannerEnvironment.Create();
        var item = new CameraItem("1", "DCIM/photo.jpg", "photo.jpg", 5, BaseTime, null);
        var planner = new CameraImportPlanner(new MediaClassifier());

        var firstPass = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());
        var original = firstPass.Batches.SelectMany(b => b.Items).Single().StagingPath;
        Directory.CreateDirectory(Path.GetDirectoryName(original)!);

        // Even a symlink whose target has exactly the right length must not count as staged.
        var decoy = Path.Combine(env.StagingRoot, "decoy.bin");
        File.WriteAllBytes(decoy, new byte[5]);
        try
        {
            File.CreateSymbolicLink(original, decoy);
        }
        catch (Exception ex) when (ex is PlatformNotSupportedException or UnauthorizedAccessException or IOException)
        {
            Assert.Inconclusive($"Symbolic links unavailable: {ex.Message}");
            return;
        }

        var plan = planner.Plan(env.StagingRoot, "sn:X", [item], new CameraImportLedger());

        var replanned = plan.Batches.SelectMany(b => b.Items).Single();
        Assert.IsFalse(replanned.AlreadyStaged);
        Assert.AreNotEqual(original, replanned.StagingPath);
        StringAssert.Contains(Path.GetFileName(replanned.StagingPath), "_2");
    }

    // ---------------------------------------------------------------- ScanStagedCameraFolder + ImportAsync

    [TestMethod]
    public async Task StagedImport_OnSameVolumeAsDestination_ReachesSafeToReuseWithIdenticalBytes()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        var stagedBytes = new byte[2048];
        new Random(42).NextBytes(stagedBytes);
        env.AddStagedFile("sn_x/DCIM/photo.jpg", stagedBytes, new DateTime(2026, 1, 2, 10, 0, 0));

        var coordinator = env.CreateCoordinator();
        var scan = coordinator.ScanStagedCameraFolder(env.StagingRoot);

        Assert.IsTrue(scan.IsReady, scan.Message);
        Assert.IsTrue(scan.Session!.IsAppStaging);

        var result = await coordinator.ImportAsync(scan.Session, env.DestinationRoot, "Event");

        Assert.IsTrue(
            result.IsSafeToReuse,
            $"{result.Message} Errors: {string.Join(" | ", result.Summary.Errors)}");
        Assert.AreEqual(1, result.Summary.Copied);
        var copied = Path.Combine(env.DestinationRoot, "2026", "2026-01-02_Event", "JPG", "photo.jpg");
        Assert.IsTrue(File.Exists(copied));
        CollectionAssert.AreEqual(stagedBytes, File.ReadAllBytes(copied));
    }

    [TestMethod]
    public async Task StagedImport_SameNameDifferentContentTwice_NeverOverwritesAndCreatesSuffix()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        env.AddStagedFile("DCIM/photo.jpg", "NEW-CONTENT"u8.ToArray(), new DateTime(2026, 2, 3));
        var coordinator = env.CreateCoordinator();

        var first = await coordinator.ImportAsync(
            coordinator.ScanStagedCameraFolder(env.StagingRoot).Session!, env.DestinationRoot, "Event");
        Assert.IsTrue(first.IsSafeToReuse, first.Message);

        // Second batch: the camera produced a different file that maps to the same destination name.
        File.WriteAllText(Path.Combine(env.StagingRoot, "DCIM", "photo.jpg"), "DIFFERENT-CONTENT");
        File.SetLastWriteTime(Path.Combine(env.StagingRoot, "DCIM", "photo.jpg"), new DateTime(2026, 2, 3));

        var second = await coordinator.ImportAsync(
            coordinator.ScanStagedCameraFolder(env.StagingRoot).Session!, env.DestinationRoot, "Event");

        Assert.IsTrue(second.IsSafeToReuse, second.Message);
        Assert.AreEqual(1, second.Summary.Copied);
        var folder = Path.Combine(env.DestinationRoot, "2026", "2026-02-03_Event", "JPG");
        Assert.AreEqual("NEW-CONTENT", File.ReadAllText(Path.Combine(folder, "photo.jpg")));
        Assert.AreEqual("DIFFERENT-CONTENT", File.ReadAllText(Path.Combine(folder, "photo_2.jpg")));
    }

    [TestMethod]
    public async Task StagedImport_ReimportOfIdenticalContent_IsSkippedAsAlreadyBackedUp()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        env.AddStagedFile("DCIM/photo.jpg", "SAME-CONTENT"u8.ToArray(), new DateTime(2026, 3, 4));
        var coordinator = env.CreateCoordinator();

        var first = await coordinator.ImportAsync(
            coordinator.ScanStagedCameraFolder(env.StagingRoot).Session!, env.DestinationRoot, "Event");
        Assert.IsTrue(first.IsSafeToReuse, first.Message);

        var second = await coordinator.ImportAsync(
            coordinator.ScanStagedCameraFolder(env.StagingRoot).Session!, env.DestinationRoot, "Event");

        Assert.IsTrue(second.IsSafeToReuse, second.Message);
        Assert.AreEqual(0, second.Summary.Copied);
        Assert.AreEqual(1, second.Summary.SkippedAlreadyBackedUp);
    }

    [TestMethod]
    public async Task NonStagingSession_OnSameVolumeAsDestination_IsStillBlocked()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        env.AddStagedFile("DCIM/photo.jpg", "camera-data"u8.ToArray(), new DateTime(2026, 4, 5));
        var coordinator = env.CreateCoordinator();
        var scan = coordinator.ScanStagedCameraFolder(env.StagingRoot);
        Assert.IsTrue(scan.IsReady, scan.Message);

        // Identical inputs except the session is not flagged as app staging.
        var nonStagingSession = scan.Session! with { IsAppStaging = false };
        var result = await coordinator.ImportAsync(nonStagingSession, env.DestinationRoot, "Event");

        Assert.AreEqual(ImportSafetyStatus.Blocked, result.Status);
        StringAssert.Contains(result.Message, "different volume");
        Assert.IsFalse(Directory.Exists(Path.Combine(env.DestinationRoot, "2026")));
    }

    [TestMethod]
    public async Task StagedImport_MissingSourcePhysicalFingerprint_IsAllowedPastScan()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        env.AddStagedFile("DCIM/photo.jpg", "camera-data"u8.ToArray(), new DateTime(2026, 5, 6));
        // A camera staging folder may sit on a volume whose physical device identity is unknown.
        env.Provider.SetPhysicalDeviceFingerprint(env.VolumeRoot, null);
        env.Tracker.Refresh();
        var coordinator = env.CreateCoordinator();
        var scan = coordinator.ScanStagedCameraFolder(env.StagingRoot);

        Assert.IsTrue(scan.IsReady, scan.Message);
        Assert.IsTrue(string.IsNullOrWhiteSpace(scan.Session!.SourceIdentity.PhysicalDeviceFingerprint));

        // Import must still fail closed on the destination identity requirement,
        // proving only the source-side requirement was relaxed.
        var result = await coordinator.ImportAsync(scan.Session, env.DestinationRoot, "Event");
        StringAssert.Contains(result.Message, "Destination physical-device identity is unavailable");
    }

    [TestMethod]
    public void ScanStagedCameraFolder_RejectsMissingOrEmptyRoots()
    {
        using var env = StagingTestEnvironment.Create(sameVolume: true);
        var coordinator = env.CreateCoordinator();

        var missing = coordinator.ScanStagedCameraFolder(Path.Combine(env.StagingRoot, "does-not-exist"));
        Assert.AreEqual(ImportSafetyStatus.Blocked, missing.Status);
        Assert.AreEqual(ScanFailureReason.InvalidCardRoot, missing.FailureReason);

        var empty = coordinator.ScanStagedCameraFolder(env.StagingRoot);
        Assert.AreEqual(ImportSafetyStatus.Blocked, empty.Status);
        Assert.AreEqual(ScanFailureReason.NoSupportedMedia, empty.FailureReason);
    }

    // ---------------------------------------------------------------- environments

    private sealed class PlannerEnvironment : IDisposable
    {
        private readonly string _root;

        private PlannerEnvironment(string root)
        {
            _root = root;
            StagingRoot = Path.Combine(root, "staging");
            Directory.CreateDirectory(StagingRoot);
        }

        public string StagingRoot { get; }

        public static PlannerEnvironment Create()
        {
            var root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraPlanTests-{Guid.NewGuid():N}");
            return new PlannerEnvironment(root);
        }

        public void Dispose()
        {
            try { Directory.Delete(_root, recursive: true); } catch { }
        }
    }

    private sealed class StagingTestEnvironment : IDisposable
    {
        private readonly string _root;

        private StagingTestEnvironment(string root, string volumeRoot, string stagingRoot, string destinationRoot, FakeVolumeProvider provider)
        {
            _root = root;
            VolumeRoot = volumeRoot;
            StagingRoot = stagingRoot;
            DestinationRoot = destinationRoot;
            Provider = provider;
            Tracker = new StorageSessionTracker(provider);
        }

        public string VolumeRoot { get; }
        public string StagingRoot { get; }
        public string DestinationRoot { get; }
        public FakeVolumeProvider Provider { get; }
        public StorageSessionTracker Tracker { get; }

        public static StagingTestEnvironment Create(bool sameVolume)
        {
            var root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerCameraImportTests-{Guid.NewGuid():N}");
            Directory.CreateDirectory(root);
            var staging = Path.Combine(root, "staging");
            var destination = Path.Combine(root, "destination");
            Directory.CreateDirectory(staging);
            Directory.CreateDirectory(destination);

            FakeVolumeProvider provider;
            if (sameVolume)
            {
                // Staging and destination share one mounted volume, exactly like the real
                // layout where both live on the internal SSD.
                provider = new FakeVolumeProvider([
                    new MutableVolume(root, "internal-ssd", false, false, true, "physical-ssd")
                ]);
                return new StagingTestEnvironment(root, root, staging, destination, provider);
            }

            provider = new FakeVolumeProvider([
                new MutableVolume(staging, "staging-volume", false, false, true, "physical-staging"),
                new MutableVolume(destination, "destination-volume", false, false, true, "physical-destination")
            ]);
            return new StagingTestEnvironment(root, staging, staging, destination, provider);
        }

        public void AddStagedFile(string relativePath, byte[] content, DateTime timestamp)
        {
            var path = Path.Combine(StagingRoot, relativePath.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, content);
            File.SetLastWriteTime(path, timestamp);
        }

        public ImportCoordinator CreateCoordinator()
        {
            var classifier = new MediaClassifier();
            return new ImportCoordinator(
                classifier,
                Tracker,
                new CameraCardRootResolver(Provider),
                Provider);
        }

        public void Dispose()
        {
            try { Directory.Delete(_root, recursive: true); } catch { }
        }
    }

    private sealed record MutableVolume(
        string RootPath,
        string Fingerprint,
        bool IsRemovable,
        bool IsSystem,
        bool Mounted,
        string? PhysicalDeviceFingerprint);

    private sealed class FakeVolumeProvider : IStorageVolumeProvider
    {
        private readonly List<MutableVolume> _volumes;

        public FakeVolumeProvider(IEnumerable<MutableVolume> volumes)
        {
            _volumes = volumes
                .Select(v => v with { RootPath = PathSafety.Normalize(v.RootPath) })
                .ToList();
        }

        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() => _volumes
            .Where(v => v.Mounted)
            .Select(v => new MountedVolumeInfo(
                v.RootPath,
                v.Fingerprint,
                v.IsRemovable,
                v.IsSystem,
                v.PhysicalDeviceFingerprint))
            .ToArray();

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            var current = PathSafety.Normalize(path);
            while (!File.Exists(current) && !Directory.Exists(current))
            {
                var parent = Directory.GetParent(current)?.FullName;
                if (string.IsNullOrWhiteSpace(parent) || string.Equals(parent, current, PathComparison)) break;
                current = parent;
            }

            var volume = _volumes
                .Where(v => v.Mounted)
                .Where(v => PathSafety.IsSameOrDescendant(current, v.RootPath, PathComparison))
                .OrderByDescending(v => v.RootPath.Length)
                .FirstOrDefault();

            return volume is null
                ? null
                : new MountedVolumeInfo(
                    volume.RootPath,
                    volume.Fingerprint,
                    volume.IsRemovable,
                    volume.IsSystem,
                    volume.PhysicalDeviceFingerprint);
        }

        public void SetMounted(string root, bool mounted)
        {
            var normalized = PathSafety.Normalize(root);
            var index = _volumes.FindIndex(v => string.Equals(v.RootPath, normalized, PathComparison));
            if (index >= 0) _volumes[index] = _volumes[index] with { Mounted = mounted };
        }

        public void SetFingerprint(string root, string fingerprint)
        {
            var normalized = PathSafety.Normalize(root);
            var index = _volumes.FindIndex(v => string.Equals(v.RootPath, normalized, PathComparison));
            if (index >= 0) _volumes[index] = _volumes[index] with { Fingerprint = fingerprint };
        }

        public void SetPhysicalDeviceFingerprint(string root, string? fingerprint)
        {
            var normalized = PathSafety.Normalize(root);
            var index = _volumes.FindIndex(v => string.Equals(v.RootPath, normalized, PathComparison));
            if (index >= 0) _volumes[index] = _volumes[index] with { PhysicalDeviceFingerprint = fingerprint };
        }
    }
}
