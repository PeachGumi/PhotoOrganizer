using System.Diagnostics;
using System.Reflection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

/// <summary>
/// Regression tests for review findings F-01..F-04 (fullreview/05.md):
/// destination-validation hangs must release IsBusy and honor cancellation,
/// verified-card removal must not show a false blocked state, and the pending
/// card queue must drain whenever the workflow returns to idle.
/// </summary>
[TestClass]
[DoNotParallelize]
public sealed class CardWorkflowReviewFixTests
{
    [TestMethod]
    public async Task StartImportAsync_HungDestinationValidation_TimesOutAndReleasesBusy()
    {
        using var environment = WorkflowEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        await environment.PrepareAsync(viewModel);

        var previousTimeout = MainWindowViewModel.DestinationValidationTimeoutForTests;
        MainWindowViewModel.DestinationValidationTimeoutForTests = TimeSpan.FromMilliseconds(300);
        try
        {
            environment.Provider.HangEnumeration = true;
            var import = viewModel.StartImportAsync();
            await import.WaitAsync(TimeSpan.FromSeconds(15));
        }
        finally
        {
            MainWindowViewModel.DestinationValidationTimeoutForTests = previousTimeout;
        }

        Assert.IsFalse(viewModel.IsBusy, "IsBusy must be released even when destination validation hangs.");
        Assert.IsFalse(viewModel.IsSafeToReuseCurrentCard);
        Assert.IsFalse(viewModel.HasCompletedImport);
        StringAssert.Contains(viewModel.SafetyDetail, "応答しません");
        Assert.AreEqual("保存先が応答しません", viewModel.ProgressLabel);
        Assert.IsTrue(viewModel.HasInputValidationError, "An unverifiable destination must stay fail-closed.");
        Assert.AreEqual(
            0,
            Directory.EnumerateFiles(environment.DestinationPaths[0], "*", SearchOption.AllDirectories).Count(),
            "A timed-out validation must never start copying.");
    }

    [TestMethod]
    public async Task StartImportAsync_CancelDuringHungValidation_ReturnsPromptly()
    {
        using var environment = WorkflowEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        await environment.PrepareAsync(viewModel);

        environment.Provider.HangEnumeration = true;
        var import = viewModel.StartImportAsync();
        Assert.IsTrue(
            await WaitForAsync(() => viewModel.IsBusy),
            "The import never entered the busy validation phase.");
        await Task.Delay(100);

        viewModel.CancelImport();
        await import.WaitAsync(TimeSpan.FromSeconds(15));

        Assert.IsFalse(viewModel.IsBusy, "Cancellation must release IsBusy even while the storage probe hangs.");
        Assert.AreEqual("取り込みキャンセル", viewModel.ProgressLabel);
        Assert.IsFalse(viewModel.IsSafeToReuseCurrentCard);
    }

    [TestMethod]
    public async Task VerifiedCardRemovedPhysically_ShowsNeutralCompletionWithoutFalseBlocked()
    {
        using var environment = WorkflowEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        await environment.PrepareAsync(viewModel);

        await viewModel.StartImportAsync();
        Assert.IsTrue(viewModel.IsSafeToReuseCurrentCard);
        Assert.IsTrue(viewModel.HasCompletedImport);

        environment.Provider.UnmountCard();
        environment.Sessions.MarkRemoved(environment.CardPath);
        await InvokeVolumeRemovalAsync(viewModel, environment.CardPath);

        Assert.IsFalse(viewModel.HasSelectedSd);
        Assert.IsFalse(
            viewModel.SafetyDetail.Contains("必要な確認が完了していない"),
            $"A fully verified card must not be reported as unverified: {viewModel.SafetyDetail}");
        StringAssert.Contains(viewModel.SafetyHeadline, "検証済み");
        // Completion panel and safety panel must not contradict each other.
        Assert.IsTrue(viewModel.HasCompletedImport, "The verified import completion may remain visible.");
        Assert.AreNotEqual("SDカードを再利用しないでください", viewModel.SafetyHeadline);
    }

    [TestMethod]
    public async Task UnverifiedCardRemoval_DrainsPendingQueue()
    {
        using var environment = WorkflowEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        await environment.PrepareAsync(viewModel);

        // Card B arrives while the busy scan of a further scan is in flight so it queues.
        environment.Provider.BlockNextEnumeration();
        var rescan = viewModel.ScanCardAsync(environment.CardPath);
        Assert.IsTrue(
            environment.Provider.EnumerationBlocked.Wait(TimeSpan.FromSeconds(5)),
            "The re-scan did not reach the controlled enumeration gate.");
        Assert.IsNull(await viewModel.ScanCardAsync(environment.SecondaryCardPath, autoDetected: true));
        Assert.AreEqual(1, viewModel.PendingSdCount);

        // The user removes the active (unverified) card while the scan is running.
        environment.Provider.UnmountCard();
        environment.Sessions.MarkRemoved(environment.CardPath);
        await InvokeVolumeRemovalAsync(viewModel, environment.CardPath);
        environment.Provider.ReleaseEnumeration.Set();
        await rescan.WaitAsync(TimeSpan.FromSeconds(15));

        Assert.IsTrue(
            await WaitForStableIdleAsync(viewModel, 15000),
            $"The queued card must drain after the active card is removed. Log: {viewModel.LogText}");
        Assert.AreEqual(0, viewModel.PendingSdCount);
    }

    [TestMethod]
    public async Task QueuedCard_DrainsWhenBusyDropsWithoutAnyCardContext()
    {
        using var environment = WorkflowEnvironment.Create();
        using var viewModel = environment.CreateViewModel();
        await environment.PrepareAsync(viewModel);

        // F-04 regression shape: a card is queued while the busy pipeline is owned
        // by an import; once busy drops with no card context left, the queued card
        // must be scanned without needing a fresh mount event.
        environment.Provider.BlockNextEnumeration();
        var import = viewModel.StartImportAsync();
        Assert.IsTrue(
            environment.Provider.EnumerationBlocked.Wait(TimeSpan.FromSeconds(5)),
            "The import did not reach the controlled enumeration gate.");
        Assert.IsNull(await viewModel.ScanCardAsync(environment.SecondaryCardPath, autoDetected: true));
        Assert.AreEqual(1, viewModel.PendingSdCount);

        environment.Provider.ReleaseEnumeration.Set();
        await import.WaitAsync(TimeSpan.FromSeconds(15));
        Assert.IsTrue(viewModel.IsSafeToReuseCurrentCard, "The import itself must still complete normally.");

        // Verified card removed as instructed: the queued card must drain on its own.
        environment.Provider.UnmountCard();
        environment.Sessions.MarkRemoved(environment.CardPath);
        await InvokeVolumeRemovalAsync(viewModel, environment.CardPath);

        Assert.IsTrue(
            await WaitForStableIdleAsync(viewModel, 15000),
            $"The queued card must drain once the workflow returns to idle. Log: {viewModel.LogText}");
        Assert.AreEqual(0, viewModel.PendingSdCount);
    }

    private static async Task<bool> WaitForAsync(Func<bool> condition, int milliseconds = 10000)
    {
        var deadline = DateTime.Now.AddMilliseconds(milliseconds);
        while (DateTime.Now < deadline)
        {
            if (condition()) return true;
            await Task.Delay(25);
        }
        return condition();
    }

    // A no-media drain end state is observationally identical to the transient gap
    // between dequeuing and scan start, so idle must be stable before concluding.
    private static async Task<bool> WaitForStableIdleAsync(MainWindowViewModel viewModel, int milliseconds = 10000)
    {
        var deadline = DateTime.Now.AddMilliseconds(milliseconds);
        var stableSince = DateTime.MinValue;
        while (DateTime.Now < deadline)
        {
            if (viewModel.IsBusy)
            {
                stableSince = DateTime.MinValue;
            }
            else
            {
                if (stableSince == DateTime.MinValue) stableSince = DateTime.Now;
                if ((DateTime.Now - stableSince).TotalMilliseconds >= 200) return true;
            }
            await Task.Delay(25);
        }
        return false;
    }

    private static Task InvokeVolumeRemovalAsync(MainWindowViewModel viewModel, string root)
    {
        var method = typeof(MainWindowViewModel).GetMethod(
            "HandleVolumeRemovedAsync",
            BindingFlags.Instance | BindingFlags.NonPublic);
        Assert.IsNotNull(method);
        return (Task)method!.Invoke(viewModel, [root])!;
    }

    private sealed class WorkflowEnvironment : IDisposable
    {
        private WorkflowEnvironment(
            string root,
            string cardPath,
            IReadOnlyList<string> destinationPaths,
            ControlledVolumeProvider provider)
        {
            Root = root;
            CardPath = cardPath;
            DestinationPaths = destinationPaths;
            Provider = provider;
        }

        private string Root { get; }
        public string CardPath { get; }
        public string SecondaryCardPath { get; private set; } = string.Empty;
        public IReadOnlyList<string> DestinationPaths { get; }
        public ControlledVolumeProvider Provider { get; }
        public StorageSessionTracker Sessions { get; private set; } = null!;

        public static WorkflowEnvironment Create()
        {
            var root = Path.Combine(Path.GetTempPath(), $"PhotoOrganizerReviewFix-{Guid.NewGuid():N}");
            var card = Path.Combine(root, "card");
            var secondaryCard = Path.Combine(root, "secondary-card");
            var destinations = new[]
            {
                Path.Combine(root, "destination-a"),
                Path.Combine(root, "destination-b")
            };

            var media = Path.Combine(card, "DCIM", "100CAM");
            Directory.CreateDirectory(media);
            File.WriteAllBytes(Path.Combine(media, "photo.jpg"), [1, 2, 3, 4]);
            File.SetLastWriteTime(Path.Combine(media, "photo.jpg"), new DateTime(2026, 3, 4));
            Directory.CreateDirectory(Path.Combine(secondaryCard, "DCIM"));
            foreach (var destination in destinations) Directory.CreateDirectory(destination);

            var provider = new ControlledVolumeProvider(
                card,
                [
                    new MountedVolumeInfo(card, "card-volume", true, false, "card-device"),
                    new MountedVolumeInfo(secondaryCard, "secondary-card-volume", true, false, "secondary-card-device"),
                    new MountedVolumeInfo(destinations[0], "destination-a-volume", false, false, "destination-a-device"),
                    new MountedVolumeInfo(destinations[1], "destination-b-volume", false, false, "destination-b-device")
                ]);
            return new WorkflowEnvironment(root, card, destinations, provider)
            {
                SecondaryCardPath = secondaryCard
            };
        }

        public MainWindowViewModel CreateViewModel()
        {
            var sessions = new StorageSessionTracker(Provider);
            Sessions = sessions;
            var roots = new CameraCardRootResolver(Provider);
            return new MainWindowViewModel(
                Provider,
                sessions,
                roots,
                new TestPreferencesStore());
        }

        public async Task PrepareAsync(MainWindowViewModel viewModel)
        {
            var scan = await viewModel.ScanCardAsync(CardPath);
            Assert.IsNotNull(scan);
            Assert.IsTrue(scan.IsReady, scan.Message);
            viewModel.SetDestinationFromPicker(DestinationPaths[0]);
            viewModel.EventName = "撮影";
        }

        public void Dispose()
        {
            Provider.Dispose();
            try { if (Directory.Exists(Root)) Directory.Delete(Root, recursive: true); } catch { }
        }
    }

    private sealed class ControlledVolumeProvider : IStorageVolumeProvider, IDisposable
    {
        private readonly string _cardRoot;
        private readonly IReadOnlyList<MountedVolumeInfo> _volumes;
        private int _blockNextEnumeration;
        private int _cardMounted = 1;

        public ControlledVolumeProvider(string cardRoot, IReadOnlyList<MountedVolumeInfo> volumes)
        {
            _cardRoot = PathSafety.Normalize(cardRoot);
            _volumes = volumes
                .Select(volume => volume with { RootPath = PathSafety.Normalize(volume.RootPath) })
                .ToArray();
        }

        public ManualResetEventSlim EnumerationBlocked { get; } = new(false);
        public ManualResetEventSlim ReleaseEnumeration { get; } = new(false);
        public ManualResetEventSlim HangRelease { get; } = new(false);
        /// <summary>When true, every enumeration blocks forever (simulating a hung SMB volume).</summary>
        public bool HangEnumeration { get; set; }

        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public void BlockNextEnumeration()
        {
            EnumerationBlocked.Reset();
            ReleaseEnumeration.Reset();
            Volatile.Write(ref _blockNextEnumeration, 1);
        }

        public void UnmountCard() => Volatile.Write(ref _cardMounted, 0);

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            if (HangEnumeration)
            {
                // Never returns before Dispose releases the gate: simulates a kernel-level
                // SMB hang where the volume enumeration never answers.
                HangRelease.Wait();
            }

            if (Interlocked.Exchange(ref _blockNextEnumeration, 0) == 1)
            {
                EnumerationBlocked.Set();
                if (!ReleaseEnumeration.Wait(TimeSpan.FromSeconds(10)))
                {
                    throw new TimeoutException("The controlled volume enumeration was not released.");
                }
            }

            var cardMounted = Volatile.Read(ref _cardMounted) == 1;
            return _volumes
                .Where(volume => cardMounted
                    || !string.Equals(volume.RootPath, _cardRoot, PathComparison))
                .ToArray();
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            var normalized = PathSafety.Normalize(path);
            var cardMounted = Volatile.Read(ref _cardMounted) == 1;
            return _volumes
                .Where(volume => cardMounted
                    || !string.Equals(volume.RootPath, _cardRoot, PathComparison))
                .Where(volume => PathSafety.IsSameOrDescendant(normalized, volume.RootPath, PathComparison))
                .OrderByDescending(volume => volume.RootPath.Length)
                .FirstOrDefault();
        }

        public void Dispose()
        {
            ReleaseEnumeration.Set();
            HangRelease.Set();
            EnumerationBlocked.Dispose();
            ReleaseEnumeration.Dispose();
            HangRelease.Dispose();
        }
    }
}
