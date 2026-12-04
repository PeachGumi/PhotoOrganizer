using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using Avalonia.Threading;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public sealed partial class App : Application
{
    private StorageMonitor? _storageMonitor;
    private CameraHelperClient? _cameraHelperClient;
    private IClassicDesktopStyleApplicationLifetime? _desktop;
    private MainWindow? _mainWindow;
    private SettingsWindow? _settingsWindow;
    private DiagnosticsWindow? _diagnosticsWindow;
    private MainWindowViewModel? _viewModel;
    private bool _explicitQuitRequested;

    public PlatformStorageVolumeProvider StorageProvider { get; } = new();
    public StorageSessionTracker StorageSessions { get; }
    public CameraCardRootResolver CameraCardRoots { get; }

    public App()
    {
        StorageSessions = new StorageSessionTracker(StorageProvider);
        CameraCardRoots = new CameraCardRootResolver(StorageProvider);
    }

    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
    }

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            _desktop = desktop;
            desktop.ShutdownMode = ShutdownMode.OnExplicitShutdown;

            MainWindowViewModel.DestinationHashStorePath = JsonSettingsFile.GetPath("destination-hashes.json");
            CameraHelperClient? cameraHelper = null;
            try
            {
                var candidate = new CameraHelperClient();
                if (candidate.IsAvailable) cameraHelper = candidate;
                else candidate.Dispose();
            }
            catch (Exception exception)
            {
                Trace.WriteLine($"Photo Organizer camera helper initialization failed: {exception}");
            }
            _cameraHelperClient = cameraHelper;

            _viewModel = new MainWindowViewModel(
                StorageProvider,
                StorageSessions,
                CameraCardRoots,
                StorageEjectServiceFactory.Create(),
                new AppPreferencesStore(),
                cameraHelper);
            _viewModel.RequestShowWindow += ShowMainWindow;

            _mainWindow = new MainWindow(_viewModel);

            var backgroundPreferences = new BackgroundPreferencesStore().Load();
            var requestedBackground = (desktop.Args ?? [])
                .Any(argument => string.Equals(argument, "--background", StringComparison.OrdinalIgnoreCase));
            var startHidden = requestedBackground || backgroundPreferences.StartInBackground;

            if (!startHidden)
            {
                desktop.MainWindow = _mainWindow;
            }

            desktop.ShutdownRequested += OnShutdownRequested;
            desktop.Exit += OnExit;

            // Subscribe the view model before starting volume monitoring so a
            // background refresh cannot lose a mount event during startup. The
            // monitor's initial refresh runs on a worker thread.
            _storageMonitor = new StorageMonitor(StorageSessions);
            _storageMonitor.Start();
            try
            {
                _cameraHelperClient?.Start();
            }
            catch (Exception exception)
            {
                Trace.WriteLine($"Photo Organizer camera helper start failed: {exception}");
            }

            // Initial card discovery must also run when the application starts hidden.
            // A detected camera card will request that the workflow window be shown.
            var viewModel = _viewModel;
            Dispatcher.UIThread.Post(() => _ = ObserveBackgroundTaskAsync(viewModel.InitializeAsync()));
        }

        base.OnFrameworkInitializationCompleted();
    }

    private void TrayIcon_Clicked(object? sender, EventArgs e) => ShowMainWindow();

    private void ShowWindowMenu_Click(object? sender, EventArgs e) => ShowMainWindow();

    private void SettingsMenu_Click(object? sender, EventArgs e) => ShowSettingsWindow();

    private void DiagnosticsMenu_Click(object? sender, EventArgs e) => ShowDiagnosticsWindow();

    internal void ShowSettingsWindow()
    {
        if (_viewModel is null) return;
        if (_settingsWindow is null)
        {
            _settingsWindow = new SettingsWindow(_viewModel);
            _settingsWindow.Closed += (_, _) => _settingsWindow = null;
        }
        ShowUtilityWindow(_settingsWindow);
    }

    internal void ShowDiagnosticsWindow()
    {
        if (_viewModel is null) return;
        if (_diagnosticsWindow is null)
        {
            _diagnosticsWindow = new DiagnosticsWindow(_viewModel);
            _diagnosticsWindow.Closed += (_, _) => _diagnosticsWindow = null;
        }
        ShowUtilityWindow(_diagnosticsWindow);
    }

    private void QuitMenu_Click(object? sender, EventArgs e) => RequestQuit();

    private static void ShowUtilityWindow(Window window)
    {
        if (!window.IsVisible) window.Show();
        window.WindowState = WindowState.Normal;
        window.Activate();
    }

    private void ShowMainWindow()
    {
        if (_desktop is null || _mainWindow is null) return;

        if (_desktop.MainWindow is null)
        {
            _desktop.MainWindow = _mainWindow;
        }

        if (!_mainWindow.IsVisible) _mainWindow.Show();
        _mainWindow.WindowState = WindowState.Normal;
        _mainWindow.Activate();
    }

    private void RequestQuit()
    {
        if (_desktop is null) return;

        if (_viewModel?.IsBusy == true)
        {
            _viewModel.CanCloseWindow();
            ShowMainWindow();
            return;
        }

        _explicitQuitRequested = true;
        _settingsWindow?.Close();
        _diagnosticsWindow?.Close();
        _mainWindow?.AllowExplicitClose();
        _desktop.Shutdown();
    }

    private void OnShutdownRequested(object? sender, ShutdownRequestedEventArgs e)
    {
        if (_explicitQuitRequested) return;

        // Avalonia passes the shutdown reason to Closing. Do not latch it:
        // another window can still cancel shutdown and leave this one alive.
        if (_viewModel?.IsBusy != true) return;

        // A normal quit/logout request must never interrupt an active scan/import and
        // then leave the user with a stale reuse approval. Forced process termination
        // can still happen at the OS level, but safety approval is memory-only and is
        // not restored after restart.
        e.Cancel = true;
        _viewModel.CanCloseWindow();
        ShowMainWindow();
    }

    private static async Task ObserveBackgroundTaskAsync(Task task)
    {
        try
        {
            await task.ConfigureAwait(true);
        }
        catch (Exception exception)
        {
            // The view model reports operation failures itself. This guard observes
            // any unexpected exception left at the application boundary instead of
            // allowing a fire-and-forget task to become an unobserved fault.
            Trace.WriteLine($"Photo Organizer startup task failed: {exception}");
        }
    }

    private void OnExit(object? sender, ControlledApplicationLifetimeExitEventArgs e)
    {
        // Stop producers before disposing their consumer. Any callbacks already
        // posted to the dispatcher are ignored by the view model's disposed guard.
        _storageMonitor?.Dispose();
        _storageMonitor = null;

        if (_viewModel is not null)
        {
            _viewModel.RequestShowWindow -= ShowMainWindow;
            _viewModel.Dispose();
            _viewModel = null;
        }
    }
}
