using System.Reflection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class PendingCardQueueTests
{
    [TestMethod]
    public async Task EmptyAutoDetectedScan_ContinuesToCardQueuedWhileScanning()
    {
        using var temp = new TempDirectory();
        var emptyCard = Directory.CreateDirectory(Path.Combine(temp.Path, "01-empty-card")).FullName;
        var validCard = Directory.CreateDirectory(Path.Combine(temp.Path, "02-valid-card")).FullName;
        Directory.CreateDirectory(Path.Combine(emptyCard, "DCIM"));
        var validDcim = Directory.CreateDirectory(Path.Combine(validCard, "DCIM")).FullName;
        File.WriteAllText(Path.Combine(validDcim, "photo.jpg"), "camera-data");

        using var provider = new BlockingVolumeProvider(
        [
            new MountedVolumeInfo(emptyCard, "volume-empty", true, false, "device-empty"),
            new MountedVolumeInfo(validCard, "volume-valid", true, false, "device-valid")
        ]);
        var sessions = new StorageSessionTracker(provider);
        var roots = new CameraCardRootResolver(provider);
        using var viewModel = new MainWindowViewModel(provider, sessions, roots, new TestPreferencesStore());

        var firstScan = viewModel.ScanCardAsync(emptyCard, autoDetected: true);
        Assert.IsTrue(
            provider.FirstEnumerationEntered.Wait(TimeSpan.FromSeconds(5)),
            "The first scan did not enter volume enumeration in time.");
        Assert.IsTrue(viewModel.IsBusy);

        var queuedResult = await viewModel.ScanCardAsync(validCard, autoDetected: true);
        Assert.IsNull(queuedResult);
        Assert.AreEqual(1, viewModel.PendingSdCount);

        provider.ReleaseFirstEnumeration.Set();
        var firstResult = await firstScan.WaitAsync(TimeSpan.FromSeconds(10));

        Assert.IsNotNull(firstResult);
        Assert.IsTrue(firstResult.IsNoSupportedMedia);
        // The pending queue drains through the idle watcher as a fire-and-forget
        // chain, so the follow-up scan settles asynchronously.
        Assert.IsTrue(
            await WaitForAsync(() => viewModel.SelectedSdPath == PathSafety.Normalize(validCard) && !viewModel.IsBusy),
            "The queued card was not scanned after the first scan completed.");
        Assert.AreEqual("RAW:0 / JPG:1 / 動画:0", viewModel.CountLabel);
        Assert.AreEqual("取り込み準備完了", viewModel.ProgressLabel);
        Assert.AreEqual(0, viewModel.PendingSdCount);
    }

    [TestMethod]
    public async Task SafetyFailure_KeepsQueuedCardUntilFailedCardIsRemoved()
    {
        using var temp = new TempDirectory();
        var brokenCard = Directory.CreateDirectory(Path.Combine(temp.Path, "01-broken-card")).FullName;
        var validCard = Directory.CreateDirectory(Path.Combine(temp.Path, "02-valid-card")).FullName;
        var brokenDcim = Directory.CreateDirectory(Path.Combine(brokenCard, "DCIM")).FullName;
        var validDcim = Directory.CreateDirectory(Path.Combine(validCard, "DCIM")).FullName;
        File.WriteAllText(Path.Combine(brokenDcim, "broken.jpg"), "camera-data");
        File.WriteAllText(Path.Combine(validDcim, "photo.jpg"), "camera-data");

        using var provider = new BlockingVolumeProvider(
        [
            new MountedVolumeInfo(brokenCard, "volume-broken", true, false, null),
            new MountedVolumeInfo(validCard, "volume-valid", true, false, "device-valid")
        ]);
        var sessions = new StorageSessionTracker(provider);
        var roots = new CameraCardRootResolver(provider);
        using var viewModel = new MainWindowViewModel(provider, sessions, roots, new TestPreferencesStore());

        var firstScan = viewModel.ScanCardAsync(brokenCard, autoDetected: true);
        Assert.IsTrue(
            provider.FirstEnumerationEntered.Wait(TimeSpan.FromSeconds(5)),
            "The first scan did not enter volume enumeration in time.");

        Assert.IsNull(await viewModel.ScanCardAsync(validCard, autoDetected: true));
        Assert.AreEqual(1, viewModel.PendingSdCount);

        provider.ReleaseFirstEnumeration.Set();
        var firstResult = await firstScan.WaitAsync(TimeSpan.FromSeconds(10));

        Assert.IsNotNull(firstResult);
        Assert.AreEqual(ScanFailureReason.MissingPhysicalDeviceIdentity, firstResult.FailureReason);
        Assert.AreEqual(string.Empty, viewModel.SelectedSdPath);
        // The failed card is still inserted and its context actionable: the queue
        // must not advance over the fail-closed state on its own.
        Assert.IsTrue(
            await WaitForAsync(() => viewModel.ProgressLabel == "スキャン失敗"),
            "The scan failure did not settle visibly.");
        Assert.AreEqual(1, viewModel.PendingSdCount);
        StringAssert.Contains(viewModel.SafetyDetail, "物理デバイス情報");

        sessions.MarkRemoved(brokenCard);
        await InvokeVolumeRemovalAsync(viewModel, brokenCard);

        // Once the failed card is physically removed there is nothing left to act
        // on, so the waiting card is scanned instead of stalling forever.
        Assert.IsTrue(
            await WaitForAsync(() =>
                viewModel.SelectedSdPath == PathSafety.Normalize(validCard)
                && viewModel.PendingSdCount == 0
                && !viewModel.IsBusy),
            $"The queued card did not drain after the failed card was removed. Log: {viewModel.LogText}");
    }

    [TestMethod]
    public async Task QueueDrain_StopsOnSafetyFailureAndLeavesLaterCardPending()
    {
        using var temp = new TempDirectory();
        var emptyCard = Directory.CreateDirectory(Path.Combine(temp.Path, "01-empty-card")).FullName;
        var brokenCard = Directory.CreateDirectory(Path.Combine(temp.Path, "02-broken-card")).FullName;
        var validCard = Directory.CreateDirectory(Path.Combine(temp.Path, "03-valid-card")).FullName;
        Directory.CreateDirectory(Path.Combine(emptyCard, "DCIM"));
        var brokenDcim = Directory.CreateDirectory(Path.Combine(brokenCard, "DCIM")).FullName;
        var validDcim = Directory.CreateDirectory(Path.Combine(validCard, "DCIM")).FullName;
        File.WriteAllText(Path.Combine(brokenDcim, "broken.jpg"), "camera-data");
        File.WriteAllText(Path.Combine(validDcim, "photo.jpg"), "camera-data");

        using var provider = new BlockingVolumeProvider(
        [
            new MountedVolumeInfo(emptyCard, "volume-empty", true, false, "device-empty"),
            new MountedVolumeInfo(brokenCard, "volume-broken", true, false, null),
            new MountedVolumeInfo(validCard, "volume-valid", true, false, "device-valid")
        ]);
        var sessions = new StorageSessionTracker(provider);
        var roots = new CameraCardRootResolver(provider);
        using var viewModel = new MainWindowViewModel(provider, sessions, roots, new TestPreferencesStore());

        var firstScan = viewModel.ScanCardAsync(emptyCard, autoDetected: true);
        Assert.IsTrue(
            provider.FirstEnumerationEntered.Wait(TimeSpan.FromSeconds(5)),
            "The first scan did not enter volume enumeration in time.");

        Assert.IsNull(await viewModel.ScanCardAsync(brokenCard, autoDetected: true));
        Assert.IsNull(await viewModel.ScanCardAsync(validCard, autoDetected: true));
        Assert.AreEqual(2, viewModel.PendingSdCount);

        provider.ReleaseFirstEnumeration.Set();
        var firstResult = await firstScan.WaitAsync(TimeSpan.FromSeconds(10));

        Assert.IsNotNull(firstResult);
        Assert.IsTrue(firstResult.IsNoSupportedMedia);
        // The drain must stop at the broken card (fail-closed) and keep the later
        // card pending: the broken card's context stays actionable while inserted.
        Assert.IsTrue(
            await WaitForAsync(() => viewModel.ProgressLabel == "スキャン失敗" && !viewModel.IsBusy),
            "The drain did not stop at the broken card.");
        Assert.AreEqual(string.Empty, viewModel.SelectedSdPath);
        Assert.AreEqual(1, viewModel.PendingSdCount);
        StringAssert.Contains(viewModel.SafetyDetail, "物理デバイス情報");
    }

    private sealed class BlockingVolumeProvider(IReadOnlyList<MountedVolumeInfo> volumes)
        : IStorageVolumeProvider, IDisposable
    {
        private int _blockFirstEnumeration = 1;

        public ManualResetEventSlim FirstEnumerationEntered { get; } = new(false);
        public ManualResetEventSlim ReleaseFirstEnumeration { get; } = new(false);

        public StringComparison PathComparison => OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;

        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes()
        {
            if (Interlocked.Exchange(ref _blockFirstEnumeration, 0) == 1)
            {
                FirstEnumerationEntered.Set();
                if (!ReleaseFirstEnumeration.Wait(TimeSpan.FromSeconds(10)))
                {
                    throw new TimeoutException("Test did not release the first volume enumeration.");
                }
            }

            return volumes;
        }

        public MountedVolumeInfo? ResolveVolumeForPath(string path)
        {
            var normalized = PathSafety.Normalize(path);
            return volumes
                .Where(volume => PathSafety.IsSameOrDescendant(normalized, volume.RootPath, PathComparison))
                .OrderByDescending(volume => PathSafety.Normalize(volume.RootPath).Length)
                .FirstOrDefault();
        }

        public void Dispose()
        {
            FirstEnumerationEntered.Dispose();
            ReleaseFirstEnumeration.Dispose();
        }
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

    private static Task InvokeVolumeRemovalAsync(MainWindowViewModel viewModel, string root)
    {
        var method = typeof(MainWindowViewModel).GetMethod(
            "HandleVolumeRemovedAsync",
            BindingFlags.Instance | BindingFlags.NonPublic);
        Assert.IsNotNull(method);
        return (Task)method!.Invoke(viewModel, [root])!;
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"PhotoOrganizerPendingCards-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
