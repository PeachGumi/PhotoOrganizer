using System.Reflection;
using System.Runtime.CompilerServices;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class ApplicationShutdownTests
{
    [TestMethod]
    public void IdleShutdownRequest_IsNotCancelled()
    {
        var app = (App)RuntimeHelpers.GetUninitializedObject(typeof(App));

        var shutdownRequested = typeof(App).GetMethod(
            "OnShutdownRequested",
            BindingFlags.Instance | BindingFlags.NonPublic);
        Assert.IsNotNull(shutdownRequested);

        var eventArgs = new ShutdownRequestedEventArgs();
        shutdownRequested.Invoke(app, [null, eventArgs]);

        Assert.IsFalse(eventArgs.Cancel);
    }

    [TestMethod]
    public void IdleMainWindowClose_IsNotCancelled()
    {
        var closing = GetPrivateClosingHandler();
        var window = (MainWindow)RuntimeHelpers.GetUninitializedObject(typeof(MainWindow));

        // No view model: the close must proceed (closing the window ends the app).
        var eventArgs = CreateWindowClosingArgs(WindowCloseReason.WindowClosing);
        closing.Invoke(window, [null, eventArgs]);

        Assert.IsFalse(eventArgs.Cancel);
    }

    [TestMethod]
    public void MainWindowClose_OSShutdown_IsNotCancelled()
    {
        var closing = GetPrivateClosingHandler();
        var window = (MainWindow)RuntimeHelpers.GetUninitializedObject(typeof(MainWindow));

        var eventArgs = CreateWindowClosingArgs(WindowCloseReason.OSShutdown);
        closing.Invoke(window, [null, eventArgs]);

        Assert.IsFalse(eventArgs.Cancel);
    }

    [TestMethod]
    public void BusyMainWindowClose_IsCancelled()
    {
        using var viewModel = CreateIdleViewModel();
        SetPrivateField(viewModel, "_isScanning", true);
        Assert.IsTrue(viewModel.IsBusy);

        var window = (MainWindow)RuntimeHelpers.GetUninitializedObject(typeof(MainWindow));
        SetPrivateField(window, "_viewModel", viewModel);

        var eventArgs = CreateWindowClosingArgs(WindowCloseReason.WindowClosing);
        GetPrivateClosingHandler().Invoke(window, [null, eventArgs]);

        Assert.IsTrue(eventArgs.Cancel, "A close during an active scan/import must be cancelled.");
    }

    [TestMethod]
    public void BusyMainWindowClose_OSShutdown_IsNotCancelled()
    {
        // OS shutdown/restart must not be blocked at the window level even while busy;
        // the application-level shutdown request is the guarded path.
        using var viewModel = CreateIdleViewModel();
        SetPrivateField(viewModel, "_isScanning", true);
        Assert.IsTrue(viewModel.IsBusy);

        var window = (MainWindow)RuntimeHelpers.GetUninitializedObject(typeof(MainWindow));
        SetPrivateField(window, "_viewModel", viewModel);

        var eventArgs = CreateWindowClosingArgs(WindowCloseReason.OSShutdown);
        GetPrivateClosingHandler().Invoke(window, [null, eventArgs]);

        Assert.IsFalse(eventArgs.Cancel);
    }

    [TestMethod]
    public void IdleViewModelMainWindowClose_IsNotCancelled()
    {
        using var viewModel = CreateIdleViewModel();
        Assert.IsFalse(viewModel.IsBusy);

        var window = (MainWindow)RuntimeHelpers.GetUninitializedObject(typeof(MainWindow));
        SetPrivateField(window, "_viewModel", viewModel);

        var eventArgs = CreateWindowClosingArgs(WindowCloseReason.WindowClosing);
        GetPrivateClosingHandler().Invoke(window, [null, eventArgs]);

        Assert.IsFalse(eventArgs.Cancel, "An idle close must end the application.");
    }

    [TestMethod]
    public void BusyMainWindowClose_SurfacesVisibleNoticeInWorkflowStatus()
    {
        // Closing is silently vetoed otherwise; the status area must tell the user
        // why the window stayed open (no dialog added).
        using var viewModel = CreateIdleViewModel();
        SetPrivateField(viewModel, "_isScanning", true);
        Assert.IsFalse(viewModel.WorkflowDetail.Contains("取り込み中は閉じられません", StringComparison.Ordinal));

        viewModel.CanCloseWindow();

        StringAssert.Contains(viewModel.WorkflowDetail, "取り込み中は閉じられません");
    }

    [TestMethod]
    public void BusyMainWindowClose_NoticeClearsOnceIdle()
    {
        using var viewModel = CreateIdleViewModel();
        SetPrivateField(viewModel, "_isScanning", true);
        viewModel.CanCloseWindow();
        Assert.IsTrue(viewModel.WorkflowDetail.Contains("取り込み中は閉じられません", StringComparison.Ordinal));

        SetPrivateField(viewModel, "_isScanning", false);

        Assert.IsFalse(viewModel.WorkflowDetail.Contains("取り込み中は閉じられません", StringComparison.Ordinal),
            "The notice is only relevant while a scan/import/eject is actually running.");
    }

    private static MainWindowViewModel CreateIdleViewModel()
    {
        var provider = new EmptyVolumeProvider();
        return new MainWindowViewModel(
            provider,
            new StorageSessionTracker(provider),
            new CameraCardRootResolver(provider),
            new TestPreferencesStore());
    }

    private static void SetPrivateField(object instance, string name, object? value)
    {
        var field = instance.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
        Assert.IsNotNull(field);
        field.SetValue(instance, value);
    }

    private sealed class EmptyVolumeProvider : IStorageVolumeProvider
    {
        public StringComparison PathComparison => StringComparison.Ordinal;
        public IReadOnlyList<MountedVolumeInfo> GetMountedVolumes() => [];
        public MountedVolumeInfo? ResolveVolumeForPath(string path) => null;
    }

    private static MethodInfo GetPrivateClosingHandler()
    {
        // The base Window class exposes its own OnClosing(WindowClosingEventArgs);
        // select the two-argument private handler declared on MainWindow itself.
        var method = typeof(MainWindow).GetMethod(
            "OnClosing",
            BindingFlags.Instance | BindingFlags.NonPublic,
            binder: null,
            types: [typeof(object), typeof(WindowClosingEventArgs)],
            modifiers: null);
        Assert.IsNotNull(method);
        return method;
    }

    private static WindowClosingEventArgs CreateWindowClosingArgs(WindowCloseReason reason)
    {
        // The constructor is internal to Avalonia; invoke it reflectively.
        var ctor = typeof(WindowClosingEventArgs).GetConstructor(
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
            binder: null,
            types: [typeof(WindowCloseReason), typeof(bool)],
            modifiers: null);
        Assert.IsNotNull(ctor);
        return (WindowClosingEventArgs)ctor.Invoke([reason, true]);
    }
}
