using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using Avalonia.Media;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public sealed partial class MainWindowViewModel : INotifyPropertyChanged, IDisposable
{
    private readonly IStorageVolumeProvider _volumeProvider;
    private readonly StorageSessionTracker _storageSessions;
    private readonly CameraCardRootResolver _cardRoots;
    private readonly IStorageEjectService _storageEjectService;
    private readonly IAppPreferencesStore _preferencesStore;
    private readonly List<string> _logLines = [];
    private readonly List<string> _pendingCards = [];
    private readonly object _importStartGate = new();
    private readonly ICameraDeviceService _cameraDeviceService = new NullCameraDeviceService();
    private CameraStagingStore? _cameraStagingStore;

    private MediaClassifier _classifier;
    private ImportCoordinator _coordinator;
    private ImportScanSession? _scanSession;
    private CancellationTokenSource? _scanCancellation;
    private CancellationTokenSource? _importCancellation;
    private bool _isScanning;
    private bool _isProcessing;
    private bool _isEjecting;
    private ImportScanSession? _ejectingSession;
    private bool _ejectRemovalObserved;
    private bool _isSafeToReuseCurrentCard;
    private int _destinationValidationGeneration;
    private bool _destinationNeedsReselection;
    private bool _isCameraImportSource;
    private bool _disposed;

    private string _destinationPath;
    private string _eventName = string.Empty;
    private string _selectedSdPath = string.Empty;
    private string _selectedSdContextPath = string.Empty;
    private string _rawExtensionsText;
    private string _countLabel = "RAW:0 / JPG:0 / 動画:0";
    private string _progressLabel = "待機中";
    private int _progressValue;
    private int _progressMaximum = 1;
    private bool _progressIsIndeterminate;
    private string _lightweightInputValidationMessage = string.Empty;
    private string _destinationStorageValidationMessage = string.Empty;
    private string _lastImportBasePath = string.Empty;
    private string _completionSummary = string.Empty;
    private string _logText = string.Empty;
    private string? _settingsCorruptionNotice;
    private string? _closeBlockedNotice;
    private string _safetyHeadline = "未検証 — 最終確認が完了するまでSDカードを再利用しないでください";
    private string _safetyDetail = "判定対象: JPG/JPEG・設定済みRAW・MOV/MP4。その他の形式は取り込み・判定対象外です。";
    private IBrush _safetyBrush = Brushes.DarkOrange;
    private bool _showSafetyPanel;

    public MainWindowViewModel(
        IStorageVolumeProvider volumeProvider,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots)
        : this(volumeProvider, storageSessions, cardRoots, StorageEjectServiceFactory.Create(), new AppPreferencesStore())
    {
    }

    public MainWindowViewModel(
        IStorageVolumeProvider volumeProvider,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots,
        IAppPreferencesStore preferencesStore)
        : this(volumeProvider, storageSessions, cardRoots, StorageEjectServiceFactory.Create(), preferencesStore)
    {
    }

    public MainWindowViewModel(
        IStorageVolumeProvider volumeProvider,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots,
        IStorageEjectService storageEjectService)
        : this(volumeProvider, storageSessions, cardRoots, storageEjectService, new AppPreferencesStore())
    {
    }

    public MainWindowViewModel(
        IStorageVolumeProvider volumeProvider,
        StorageSessionTracker storageSessions,
        CameraCardRootResolver cardRoots,
        IStorageEjectService storageEjectService,
        IAppPreferencesStore preferencesStore,
        ICameraDeviceService? cameraDeviceService = null,
        CameraStagingStore? cameraStagingStore = null)
    {
        _volumeProvider = volumeProvider;
        _storageSessions = storageSessions;
        _cardRoots = cardRoots;
        _storageEjectService = storageEjectService;
        _preferencesStore = preferencesStore;
        _cameraDeviceService = cameraDeviceService ?? new NullCameraDeviceService();
        _cameraStagingStore = cameraStagingStore;

        var preferences = _preferencesStore.Load(out var corruptionWarning);
        if (!string.IsNullOrWhiteSpace(corruptionWarning))
        {
            _settingsCorruptionNotice = corruptionWarning;
        }

        _destinationPath = preferences.DestinationPath;
        _rawExtensionsText = string.Join(", ", preferences.RawExtensions);
        _classifier = new MediaClassifier(MediaClassifier.ParseRawExtensions(_rawExtensionsText));
        _coordinator = CreateCoordinator();

        _storageSessions.VolumeMounted += OnVolumeMounted;
        _storageSessions.VolumeRemoved += OnVolumeRemoved;
        PropertyChanged += OnCardWorkflowPropertyChanged;
        InitializeCameraWorkflow();

        if (_settingsCorruptionNotice is not null)
        {
            AppendLog(_settingsCorruptionNotice);
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    public event Action? RequestShowWindow;

    public string DestinationPath
    {
        get => _destinationPath;
        set
        {
            if (!SetField(ref _destinationPath, value)) return;
            DestinationNeedsReselection = false;
            SetDestinationStorageValidationMessage(string.Empty);
            ClearCompletion();
            IsSafeToReuseCurrentCard = false;
            RefreshLightweightInputValidation();
            SetNotVerified("保存先が変更されました。次の取り込み後に再検証が必要です。");
            SavePreferences();
            RaiseCommandState();
        }
    }

    public string EventName
    {
        get => _eventName;
        set
        {
            if (!SetField(ref _eventName, value)) return;
            RefreshLightweightInputValidation();
            RaiseCommandState();
        }
    }

    public string SelectedSdPath
    {
        get => _selectedSdPath;
        private set => SetField(ref _selectedSdPath, value);
    }

    private string SelectedSdContextPath
    {
        get => _selectedSdContextPath;
        set
        {
            if (string.Equals(_selectedSdContextPath, value, StringComparison.Ordinal)) return;
            _selectedSdContextPath = value;
            OnPropertyChanged(nameof(HasSelectedSd));
            OnPropertyChanged(nameof(SelectedSdDisplay));
            RaiseWorkflowState();
        }
    }

    public string RawExtensionsText
    {
        get => _rawExtensionsText;
        set
        {
            if (!SetField(ref _rawExtensionsText, value)) return;
            if (!IsBusy)
            {
                RebuildCoordinator();
                ClearScanSession();
                SetNotVerified("RAW拡張子設定が変更されました。SDカードを再スキャンしてください。");
            }
            SavePreferences();
            RaiseCommandState();
        }
    }

    public string CountLabel
    {
        get => _countLabel;
        private set
        {
            if (!SetField(ref _countLabel, value)) return;
            RaiseWorkflowState();
        }
    }

    public string ProgressLabel
    {
        get => _progressLabel;
        private set => SetField(ref _progressLabel, value);
    }

    public int ProgressValue
    {
        get => _progressValue;
        private set => SetField(ref _progressValue, value);
    }

    public int ProgressMaximum
    {
        get => _progressMaximum;
        private set => SetField(ref _progressMaximum, Math.Max(1, value));
    }

    public bool ProgressIsIndeterminate
    {
        get => _progressIsIndeterminate;
        private set => SetField(ref _progressIsIndeterminate, value);
    }

    public string InputValidationMessage => !string.IsNullOrWhiteSpace(_lightweightInputValidationMessage)
        ? _lightweightInputValidationMessage
        : _destinationStorageValidationMessage;

    public bool HasInputValidationError => !string.IsNullOrWhiteSpace(InputValidationMessage);

    public string LastImportBasePath
    {
        get => _lastImportBasePath;
        private set
        {
            if (!SetField(ref _lastImportBasePath, value)) return;
            OnPropertyChanged(nameof(HasCompletedImport));
        }
    }

    public string CompletionSummary
    {
        get => _completionSummary;
        private set
        {
            if (!SetField(ref _completionSummary, value)) return;
            OnPropertyChanged(nameof(HasCompletedImport));
        }
    }

    public bool HasCompletedImport => !string.IsNullOrWhiteSpace(LastImportBasePath)
        && !string.IsNullOrWhiteSpace(CompletionSummary);

    public string LogText
    {
        get => _logText;
        private set => SetField(ref _logText, value);
    }

    public string SafetyHeadline
    {
        get => _safetyHeadline;
        private set => SetField(ref _safetyHeadline, value);
    }

    public string SafetyDetail
    {
        get => _safetyDetail;
        private set => SetField(ref _safetyDetail, value);
    }

    public IBrush SafetyBrush
    {
        get => _safetyBrush;
        private set => SetField(ref _safetyBrush, value);
    }

    public bool ShowSafetyPanel
    {
        // Card reuse safety only concerns the SD card workflow; while the camera is
        // the chosen source the panel stays out of the way. The stored state is
        // preserved so switching back to SD restores the exact verdict.
        get => _showSafetyPanel && !IsCameraImportSource;
        private set => SetField(ref _showSafetyPanel, value);
    }

    public bool IsSafeToReuseCurrentCard
    {
        get => _isSafeToReuseCurrentCard;
        private set
        {
            if (!SetField(ref _isSafeToReuseCurrentCard, value)) return;
            OnPropertyChanged(nameof(CanImport));
            OnPropertyChanged(nameof(CanEjectSelectedSd));
            OnPropertyChanged(nameof(ShowStartButton));
            RaiseWorkflowState();
        }
    }

    // Hiding start on a verified card is an SD-card rule: reuse means the same card
    // must not be imported twice, but it has nothing to do with a camera import.
    public bool ShowStartButton => IsCameraImportSource || !IsSafeToReuseCurrentCard;

    public bool DestinationNeedsReselection
    {
        get => _destinationNeedsReselection;
        private set
        {
            if (!SetField(ref _destinationNeedsReselection, value)) return;
            OnPropertyChanged(nameof(CanImport));
            RaiseWorkflowState();
        }
    }

    public bool IsBusy => _isScanning || _isProcessing || _isEjecting;
    public bool IsProcessing => _isProcessing;
    public bool IsEjecting => _isEjecting;
    public bool HasSelectedSd => !string.IsNullOrWhiteSpace(SelectedSdContextPath);
    public bool ShowMediaSummary => _scanSession is not null;
    public string SelectedSdDisplay => HasSelectedSd ? SelectedSdContextPath : "未選択";
    /// <summary>True while the camera source card is chosen instead of the SD card.</summary>
    public bool IsCameraImportSource
    {
        get => _isCameraImportSource;
        set
        {
            if (value) TrySelectCameraSource();
            else TrySelectSdSource();
        }
    }

    public bool IsSdImportSource
    {
        get => !_isCameraImportSource;
        set
        {
            if (value) TrySelectSdSource();
            else TrySelectCameraSource();
        }
    }

    public bool CanImport => !IsBusy
        && !(IsSdImportSource && IsSafeToReuseCurrentCard)
        && !DestinationNeedsReselection
        && !HasInputValidationError
        && !string.IsNullOrWhiteSpace(DestinationPath)
        && !string.IsNullOrWhiteSpace(EventName)
        && (IsCameraImportSource
            ? CameraImportAvailable && HasConnectedCameras
            : _scanSession is not null);

    /// <summary>Short single-line reason shown beside the start button when it is disabled.</summary>
    public string ImportBlockReason
    {
        get
        {
            if (CanImport || IsBusy) return string.Empty;
            if (IsCameraImportSource)
            {
                if (!HasConnectedCameras) return "カメラが接続されていません";
            }
            else
            {
                if (IsSafeToReuseCurrentCard) return string.Empty;
                if (_scanSession is null)
                {
                    return HasSelectedSd
                        ? "SDカードの確認が完了していません。カードを挿し直すか選択し直してください"
                        : "SDカードが挿入されていません";
                }
            }
            if (DestinationNeedsReselection) return "保存先を選び直してください";
            if (string.IsNullOrWhiteSpace(DestinationPath)) return "保存先が未設定です";
            if (string.IsNullOrWhiteSpace(EventName)) return "イベント名が未入力です";
            if (HasInputValidationError) return InputValidationMessage;
            return string.Empty;
        }
    }

    public bool HasImportBlockReason => !string.IsNullOrWhiteSpace(ImportBlockReason);

    // The user can freely pick either source card while idle; picking one never starts
    // anything by itself. While a scan/import/eject runs, selection is locked so the
    // active workflow cannot silently switch sources underneath.
    internal bool TrySelectSdSource()
    {
        if (_disposed || IsBusy || !_isCameraImportSource) return !_isCameraImportSource;
        ApplyImportSource(camera: false);
        return true;
    }

    internal bool TrySelectCameraSource()
    {
        if (_disposed || IsBusy || !CameraImportAvailable || _isCameraImportSource) return _isCameraImportSource;
        ApplyImportSource(camera: true);
        return true;
    }

    private void ApplyImportSource(bool camera)
    {
        if (_isCameraImportSource == camera) return;
        _isCameraImportSource = camera;
        OnPropertyChanged(nameof(IsCameraImportSource));
        OnPropertyChanged(nameof(IsSdImportSource));
        OnPropertyChanged(nameof(ShowSafetyPanel));
        OnPropertyChanged(nameof(CanImport));
        OnPropertyChanged(nameof(ShowStartButton));
        RefreshLightweightInputValidation();
        RaiseCommandState();
    }

    public bool CanCancel => _isScanning || _isProcessing;
    public int PendingSdCount => _pendingCards.Count;
    public bool HasPendingCards => PendingSdCount > 0;
    public string PendingSdText => PendingSdCount == 0
        ? string.Empty
        : $"待機中のSDカード: {PendingSdCount} 枚";

    public string WorkflowHeadline
    {
        get
        {
            if (_isScanning) return "SDカードを確認しています";
            if (_isProcessing) return "取り込みと安全確認を実行しています";
            if (_isEjecting) return "SDカードを取り出しています";
            if (IsCameraImportSource)
            {
                if (!HasConnectedCameras) return "USBケーブルでカメラを接続してください";
                if (string.IsNullOrWhiteSpace(DestinationPath)) return "保存先を選択してください";
                if (string.IsNullOrWhiteSpace(EventName)) return "イベント名を入力してください";
                return "カメラから取り込む準備ができました";
            }
            if (IsSafeToReuseCurrentCard && _scanSession is not null) return "取り込みと検証が完了しました";
            if (_scanSession is null && HasSelectedSd) return "SDカードを再選択してください";
            if (_scanSession is null) return "SDカードを選択してください";
            if (DestinationNeedsReselection) return "保存先を再選択してください";
            if (string.IsNullOrWhiteSpace(DestinationPath)) return "保存先を選択してください";
            if (string.IsNullOrWhiteSpace(EventName)) return "イベント名を入力してください";
            if (HasInputValidationError) return "入力内容を確認してください";
            return "取り込みの準備ができました";
        }
    }

    public string WorkflowDetail
    {
        get
        {
            var detail = ComputeWorkflowDetail();
            var notices = new List<string>(2);
            if (!string.IsNullOrWhiteSpace(_settingsCorruptionNotice)) notices.Add(_settingsCorruptionNotice);
            if (!string.IsNullOrWhiteSpace(_closeBlockedNotice) && IsBusy) notices.Add(_closeBlockedNotice);
            return notices.Count == 0
                ? detail
                : string.Join(Environment.NewLine, notices) + Environment.NewLine + detail;
        }
    }

    private string ComputeWorkflowDetail()
    {
        {
            if (_isScanning)
            {
                return "カード全体をスキャンして、対象ファイルとストレージの状態を確認しています。完了までカードを取り外さないでください。";
            }

            if (_isProcessing && IsCameraImportSource)
            {
                return "カメラから転送したファイルを保存先へコピーし、実ファイルとSHA-256を照合します。完了までカメラを取り外さないでください。";
            }

            if (_isProcessing)
            {
                return "コピー後にSDカードを再スキャンし、保存先の実ファイルとSHA-256を照合します。完了表示までカードを取り外さないでください。";
            }

            if (_isEjecting)
            {
                return "SDカードを安全に取り出しています。完了するまでカードや保存先を変更しないでください。";
            }

            if (IsCameraImportSource)
            {
                if (!HasConnectedCameras)
                {
                    return "カメラの電源を入れ、USBケーブルで接続してください。接続するとこの画面で取り込めるようになります。";
                }
                if (string.IsNullOrWhiteSpace(DestinationPath))
                {
                    return "写真ライブラリの親フォルダを指定してください。保存先は次回起動時も保持されます。";
                }
                if (string.IsNullOrWhiteSpace(EventName))
                {
                    return "この撮影を識別できる短い名前を入力してください。例: 旅行、運動会、撮影会。";
                }
                return "カメラ内の対応する写真・動画をすべて転送して取り込みます。カメラの内容は読み取り専用で、カメラ側は変更されません。";
            }

            if (IsSafeToReuseCurrentCard && _scanSession is not null)
            {
                return "SDカードを再利用できます。保存先を開いて確認することもできます。カードを取り外すか別のカードを選択すると次の取り込みへ進めます。";
            }

            if (_scanSession is null && HasSelectedSd)
            {
                return "選択したカードの確認が完了していません。下の状態を確認し、カードを挿し直すかSDカード欄の「選択…」から選択し直してください。";
            }

            if (_scanSession is null)
            {
                return "SDカードを挿すと自動検出します。検出されない場合はSDカード欄の「選択…」からカード内のフォルダを選択してください。";
            }

            if (DestinationNeedsReselection)
            {
                return "設定していた保存先が取り外されました。「選択…」から現在利用できる保存先を選び直してください。";
            }

            if (string.IsNullOrWhiteSpace(DestinationPath))
            {
                return "写真ライブラリの親フォルダを指定してください。保存先は次回起動時も保持されます。";
            }

            if (string.IsNullOrWhiteSpace(EventName))
            {
                return "この撮影を識別できる短い名前を入力してください。例: 旅行、運動会、撮影会。";
            }

            if (HasInputValidationError)
            {
                return InputValidationMessage;
            }

            return $"{CountLabel} を確認しました。保存先プレビューを確認して、取り込みを開始してください。";
        }
    }

    public void SetDestinationFromPicker(string path)
    {
        if (_disposed || IsBusy) return;

        var wasBlocked = DestinationNeedsReselection;
        DestinationNeedsReselection = false;
        if (string.Equals(DestinationPath, path, _storageSessions.PathComparison))
        {
            if (wasBlocked && HasSelectedSd && !IsSafeToReuseCurrentCard)
            {
                SetNotVerified("保存先を再確認しました。取り込み後の最終検証が完了するまでSDカードを再利用しないでください。");
            }
            _destinationStorageValidationMessage = string.Empty;
            RefreshLightweightInputValidation();
            RaiseCommandState();
            return;
        }

        DestinationPath = path;
    }

    internal enum DestinationValidationOutcome
    {
        Completed,
        TimedOut
    }

    public Task ValidateDestinationAsync() => ValidateDestinationAsync(CancellationToken.None);

    // The probe touches the destination volume (Directory.Exists) and the platform
    // volume enumeration (StorageSessionTracker.Capture). On a hung NAS/SMB mount both
    // can block inside the kernel forever, so the probe is abandoned on timeout or
    // cancellation instead of awaited: callers must never inherit the hang.
    internal async Task<DestinationValidationOutcome> ValidateDestinationAsync(CancellationToken cancellationToken)
    {
        if (_disposed) return DestinationValidationOutcome.Completed;

        RefreshLightweightInputValidation();
        if (!string.IsNullOrWhiteSpace(_lightweightInputValidationMessage)) return DestinationValidationOutcome.Completed;

        var session = _scanSession;
        var destination = DestinationPath;
        if (session is null || string.IsNullOrWhiteSpace(destination))
        {
            SetDestinationStorageValidationMessage(string.Empty);
            return DestinationValidationOutcome.Completed;
        }

        var generation = Interlocked.Increment(ref _destinationValidationGeneration);
        string validationMessage;
        var timedOut = false;
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(DestinationValidationTimeoutForTests);
        var probe = Task.Run(() => GetDestinationStorageValidationMessage(session, destination));
        try
        {
            validationMessage = await probe.WaitAsync(timeout.Token).ConfigureAwait(true);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            ObserveAbandonedProbe(probe);
            throw;
        }
        catch (OperationCanceledException)
        {
            ObserveAbandonedProbe(probe);
            timedOut = true;
            validationMessage = "保存先が応答しません。接続状態を確認し、利用できる保存先を選び直してください。";
        }
        catch (Exception exception)
        {
            ObserveAbandonedProbe(probe);
            AppendLog($"保存先の事前確認に失敗: {exception.Message}");
            validationMessage = "保存先の状態を確認できませんでした。「選択…」から保存先を選び直してください。";
        }

        if (_disposed
            || generation != Volatile.Read(ref _destinationValidationGeneration)
            || !ReferenceEquals(session, _scanSession)
            || !string.Equals(destination, DestinationPath, StringComparison.Ordinal))
        {
            return timedOut ? DestinationValidationOutcome.TimedOut : DestinationValidationOutcome.Completed;
        }

        SetDestinationStorageValidationMessage(validationMessage);
        if (timedOut)
        {
            AppendLog("保存先の確認がタイムアウトしました。保存先が応答しないため取り込みを開始できません。");
        }
        return timedOut ? DestinationValidationOutcome.TimedOut : DestinationValidationOutcome.Completed;
    }

    // The abandoned probe thread may be stuck in a kernel call forever. Its completion
    // (if it ever happens) must not surface as an unobserved task exception.
    private static void ObserveAbandonedProbe(Task<string> probe) =>
        _ = probe.ContinueWith(
            completed => { _ = completed.Exception; },
            CancellationToken.None,
            TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);

    public bool CanCloseWindow()
    {
        if (_disposed || !IsBusy) return true;

        // The close is vetoed; without a visible status change the window just
        // stays open and the user reads it as a frozen app. Show the reason in the
        // persistent workflow status area instead of adding a dialog.
        _closeBlockedNotice = "取り込み中は閉じられません。終わるまで待つかキャンセルしてください";
        AppendLog("処理中の通常終了を抑止しました。必要ならキャンセルして処理終了後に閉じてください。");
        RaiseWorkflowState();
        return false;
    }

    public void ReportAuxiliaryFailure(string operation, Exception exception)
    {
        if (_disposed) return;
        ProgressLabel = $"{operation}に失敗しました";
        AppendLog($"{operation}失敗: {exception.Message}");
    }

    /// <summary>Set by the real app before construction; tests keep an in-memory store.</summary>
    internal static string? DestinationHashStorePath { get; set; }

    /// <summary>Test seam: shrink the destination-probe timeout so hung-storage tests stay fast.</summary>
    internal static TimeSpan DestinationValidationTimeoutForTests { get; set; } = TimeSpan.FromSeconds(30);

    private readonly DestinationHashStore _destinationHashStore = CreateDestinationHashStore();

    private static DestinationHashStore CreateDestinationHashStore()
    {
        var path = DestinationHashStorePath;
        if (path is null) return new DestinationHashStore();
        var initial = JsonSettingsFile.Load<Dictionary<string, DestinationHashEntry>?>(path, null);
        return new DestinationHashStore(initial, snapshot => JsonSettingsFile.Save(path, snapshot, out _));
    }

    private ImportCoordinator CreateCoordinator() => new(
        _classifier,
        _storageSessions,
        _cardRoots,
        _volumeProvider,
        destinationHashStore: _destinationHashStore);

    private void RebuildCoordinator()
    {
        _classifier = new MediaClassifier(MediaClassifier.ParseRawExtensions(RawExtensionsText));
        _coordinator = CreateCoordinator();
    }

    private void UpdateCounts(IEnumerable<string> files)
    {
        var raw = 0;
        var jpg = 0;
        var video = 0;
        foreach (var file in files)
        {
            switch (_classifier.Classify(file))
            {
                case MediaKind.Raw: raw++; break;
                case MediaKind.Jpeg: jpg++; break;
                case MediaKind.Video: video++; break;
            }
        }
        CountLabel = $"RAW:{raw} / JPG:{jpg} / 動画:{video}";
    }

    private void SetBlocked(string message)
    {
        SafetyHeadline = "SDカードを再利用しないでください";
        SafetyDetail = message;
        SafetyBrush = Brushes.IndianRed;
        if (HasSelectedSd || IsBusy || ShowSafetyPanel) ShowSafetyPanel = true;
    }

    private void SetNotVerified(string detail)
    {
        SafetyHeadline = "未検証 — 最終確認が完了するまでSDカードを再利用しないでください";
        SafetyDetail = detail;
        SafetyBrush = Brushes.DarkOrange;
        if (HasSelectedSd || IsBusy || ShowSafetyPanel) ShowSafetyPanel = true;
    }

    private void ClearScanSession()
    {
        _scanSession = null;
        OnPropertyChanged(nameof(ShowMediaSummary));
        SelectedSdPath = string.Empty;
        SelectedSdContextPath = string.Empty;
        CountLabel = "RAW:0 / JPG:0 / 動画:0";
        ShowSafetyPanel = false;
        IsSafeToReuseCurrentCard = false;
        _destinationStorageValidationMessage = string.Empty;
        RefreshLightweightInputValidation();
        RaiseCommandState();
    }

    private void ClearCompletion()
    {
        LastImportBasePath = string.Empty;
        CompletionSummary = string.Empty;
    }

    private void SetCompletion(ImportSummary summary, int verified, bool fullSyncUnsupported)
    {
        LastImportBasePath = summary.BasePath;
        var durability = fullSyncUnsupported ? "書き出し確定（fsync）" : "永続化";
        CompletionSummary = summary.Copied == 0 && summary.SkippedAlreadyBackedUp > 0
            ? $"新規コピーなし・既存コピーを検証済み。{verified} 件について、保存先の実ファイルとSHA-256一致・{durability}を確認しました。"
            : $"{verified} 件の写真・動画について、保存先の実ファイルとSHA-256一致・{durability}を確認しました。";
    }

    private void SetProgressState(string label, int current = 0, int total = 1, bool indeterminate = false)
    {
        ProgressLabel = label;
        ProgressMaximum = total;
        ProgressValue = Math.Clamp(current, 0, ProgressMaximum);
        ProgressIsIndeterminate = indeterminate;
    }

    private void ApplyImportProgress(ImportProgress update)
    {
        switch (update.Phase)
        {
            case ImportProgressPhase.Copying:
                {
                    var total = Math.Max(1, update.Total);
                    var isComplete = update.Current >= update.Total;
                    var displayCurrent = isComplete ? update.Total : Math.Min(update.Current + 1, update.Total);
                    SetProgressState(
                        isComplete ? "コピー完了 — SDカードの安全確認へ進みます" : $"コピー中 {displayCurrent} / {update.Total}",
                        update.Current,
                        total,
                        indeterminate: false);
                    break;
                }
            case ImportProgressPhase.CheckingDestination:
                SetProgressState(
                    $"保存先ライブラリを照合中 {update.Current:N0}件…",
                    0,
                    1,
                    indeterminate: true);
                break;
            case ImportProgressPhase.Rescanning:
                SetProgressState("SDカードを再スキャン中…", 0, Math.Max(1, update.Total), indeterminate: true);
                break;
            case ImportProgressPhase.Verifying:
                SetProgressState("保存先のサイズ・SHA-256・永続化を検証中…", update.Current, Math.Max(1, update.Total), indeterminate: true);
                break;
            case ImportProgressPhase.Scanning:
                SetProgressState("SDカードを確認中…", update.Current, Math.Max(1, update.Total), indeterminate: true);
                break;
        }
    }

    private void RefreshLightweightInputValidation()
    {
        var message = string.Empty;
        var session = _scanSession;

        if (!IsCameraImportSource && session is not null && !string.IsNullOrWhiteSpace(DestinationPath))
        {
            try
            {
                var destination = PathSafety.Normalize(DestinationPath);
                if (PathSafety.IsSameOrDescendant(destination, session.CardRoot, _storageSessions.PathComparison)
                    || PathSafety.IsSameOrDescendant(session.CardRoot, destination, _storageSessions.PathComparison))
                {
                    message = "保存先にはSDカード自身や、その親・子フォルダを指定できません。別のストレージ上のフォルダを選択してください。";
                }
            }
            catch
            {
                message = "保存先のパスを確認してください。「選択…」からフォルダを選ぶと確実です。";
            }
        }

        if (string.IsNullOrWhiteSpace(message) && !string.IsNullOrWhiteSpace(EventName))
        {
            var sanitized = ImportCoordinator.SanitizeEventName(EventName.Trim());
            if (string.IsNullOrWhiteSpace(sanitized))
            {
                message = "イベント名にフォルダ名として使える文字を入力してください。";
            }
        }

        if (string.Equals(_lightweightInputValidationMessage, message, StringComparison.Ordinal)) return;
        _lightweightInputValidationMessage = message;
        RaiseInputValidationState();
    }

    private string GetDestinationStorageValidationMessage(ImportScanSession session, string destinationPath)
    {
        string destination;
        try
        {
            destination = PathSafety.Normalize(destinationPath);
        }
        catch
        {
            return "保存先のパスを確認してください。「選択…」からフォルダを選ぶと確実です。";
        }

        if (!Directory.Exists(destination))
        {
            return "保存先フォルダが見つかりません。接続状態を確認して、現在利用できるフォルダを選択してください。";
        }

        var identity = _storageSessions.Capture(destination);
        if (identity is null)
        {
            return "保存先のストレージ情報を確認できません。「選択…」から別の保存先を選択してください。";
        }

        if (string.IsNullOrWhiteSpace(identity.PhysicalDeviceFingerprint))
        {
            return "保存先の物理ストレージを安全に確認できません。物理デバイスを識別できる別の保存先を選択してください。";
        }

        if (identity.SessionId == session.SourceIdentity.SessionId
            || string.Equals(identity.Fingerprint, session.SourceIdentity.Fingerprint, StringComparison.Ordinal))
        {
            return "保存先はSDカードとは別のボリュームを選択してください。";
        }

        if (string.Equals(identity.PhysicalDeviceFingerprint, session.SourceIdentity.PhysicalDeviceFingerprint, StringComparison.Ordinal))
        {
            return "保存先はSDカードとは別の物理ストレージを選択してください。同じ物理ドライブ内の別ボリュームは使用できません。";
        }

        return string.Empty;
    }

    private void SetDestinationStorageValidationMessage(string message)
    {
        if (string.Equals(_destinationStorageValidationMessage, message, StringComparison.Ordinal)) return;
        _destinationStorageValidationMessage = message;
        RaiseInputValidationState();
    }

    private void RaiseInputValidationState()
    {
        OnPropertyChanged(nameof(InputValidationMessage));
        OnPropertyChanged(nameof(HasInputValidationError));
        OnPropertyChanged(nameof(CanImport));
        RaiseWorkflowState();
    }

    public void ReportUiFailure(string operation, Exception exception) =>
        ReportOperationFailure(operation, exception);

    private void ReportOperationFailure(string operation, Exception exception)
    {
        if (_disposed)
        {
            Trace.WriteLine($"Photo Organizer {operation} failed after disposal: {exception}");
            return;
        }

        try
        {
            SetBlocked($"{operation}中に予期しないエラーが発生しました。SDカードを再利用しないでください。");
            SetProgressState($"{operation}失敗");
            AppendLog($"{operation}失敗（予期しないエラー）: {exception.Message}");
        }
        catch (Exception reportException)
        {
            // A failing PropertyChanged subscriber must not turn a recoverable
            // operation error into an unhandled dispatcher exception.
            Trace.WriteLine($"Photo Organizer could not report {operation} failure: {reportException}");
        }
    }

    private void AppendLog(string message)
    {
        var timestamp = DateTime.Now.ToString("HH:mm:ss");
        _logLines.Add($"{timestamp} {message}");
        if (_logLines.Count > 1000) _logLines.RemoveRange(0, _logLines.Count - 1000);
        LogText = string.Join(Environment.NewLine, _logLines);
    }

    private void SavePreferences()
    {
        var preferences = new AppPreferences(
            DestinationPath,
            MediaClassifier.ParseRawExtensions(RawExtensionsText));
        if (!_preferencesStore.Save(preferences, out var error) && !string.IsNullOrWhiteSpace(error))
        {
            AppendLog($"設定保存失敗: {error}");
            return;
        }

        if (_settingsCorruptionNotice is not null)
        {
            // The user re-saved preferences; the backup path was already logged and
            // the notice has served its purpose, so drop it from the status area.
            _settingsCorruptionNotice = null;
            RaiseWorkflowState();
        }
    }

    private void RaiseCommandState()
    {
        if (!IsBusy && _closeBlockedNotice is not null)
        {
            // Notice lifecycle: only relevant while the operation is actually running.
            _closeBlockedNotice = null;
        }

        OnPropertyChanged(nameof(IsBusy));
        OnPropertyChanged(nameof(IsProcessing));
        OnPropertyChanged(nameof(IsEjecting));
        OnPropertyChanged(nameof(CanImport));
        OnPropertyChanged(nameof(CanCancel));
        OnPropertyChanged(nameof(CanEjectSelectedSd));
        RaiseWorkflowState();
    }

    private void RaiseWorkflowState()
    {
        OnPropertyChanged(nameof(WorkflowHeadline));
        OnPropertyChanged(nameof(WorkflowDetail));
        OnPropertyChanged(nameof(ImportBlockReason));
        OnPropertyChanged(nameof(HasImportBlockReason));
    }

    private void RaisePendingState()
    {
        OnPropertyChanged(nameof(PendingSdCount));
        OnPropertyChanged(nameof(HasPendingCards));
        OnPropertyChanged(nameof(PendingSdText));
    }

    private bool SetField<T>(ref T field, T value, [CallerMemberName] string? propertyName = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return false;
        field = value;
        OnPropertyChanged(propertyName);
        return true;
    }

    private void OnPropertyChanged([CallerMemberName] string? propertyName = null) =>
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));

    public void Dispose()
    {
        if (_disposed) return;

        _disposed = true;
        _storageSessions.VolumeMounted -= OnVolumeMounted;
        _storageSessions.VolumeRemoved -= OnVolumeRemoved;
        PropertyChanged -= OnCardWorkflowPropertyChanged;

        try { _scanCancellation?.Cancel(); }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer scan cancellation during disposal failed: {exception}");
        }

        try { _importCancellation?.Cancel(); }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer import cancellation during disposal failed: {exception}");
        }

        DisposeCameraWorkflow();
    }
}
