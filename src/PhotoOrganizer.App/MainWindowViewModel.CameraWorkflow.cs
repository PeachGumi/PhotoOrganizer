using System.Diagnostics;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.App;

public sealed partial class MainWindowViewModel
{
    private const long CameraStagingHeadroomBytes = 1L * 1024 * 1024 * 1024;
    private const long CameraTransferFloorBytesPerSecond = 1L * 1024 * 1024;
    private static readonly TimeSpan CameraTransferMinimumTimeout = TimeSpan.FromMinutes(1);
    private static readonly TimeSpan CameraTransferMaximumTimeout = TimeSpan.FromMinutes(30);

    private readonly List<CameraDeviceInfo> _connectedCameras = [];
    private string _cameraStatusText = "カメラ: 未接続";
    private string _cameraDetailText = string.Empty;
    private string? _activeCameraImportDeviceId;

    internal ImportCoordinator? CameraImportCoordinatorOverride { get; set; }

    /// <summary>Upper bound of one staged batch; tests shrink it to exercise multi-batch runs.</summary>
    internal long CameraMaxBatchBytes { get; set; } = CameraImportPlanner.DefaultMaxBatchBytes;

    public bool CameraImportAvailable => _cameraDeviceService.IsAvailable;

    public bool HasConnectedCameras => _connectedCameras.Count > 0;

    public bool CanImportFromCamera => CameraImportAvailable
        && HasConnectedCameras
        && !IsBusy
        && !string.IsNullOrWhiteSpace(DestinationPath);

    public string CameraStatusText
    {
        get => _cameraStatusText;
        private set
        {
            if (SetField(ref _cameraStatusText, value)) OnPropertyChanged(nameof(CameraCardStatusText));
        }
    }

    /// <summary>Status inside the camera source card, whose title already says カメラ.</summary>
    public string CameraCardStatusText => CameraStatusText.StartsWith("カメラ: ", StringComparison.Ordinal)
        ? CameraStatusText["カメラ: ".Length..]
        : CameraStatusText;

    public string CameraDetailText
    {
        get => _cameraDetailText;
        private set
        {
            if (!SetField(ref _cameraDetailText, value)) return;
            OnPropertyChanged(nameof(HasCameraDetail));
        }
    }

    public bool HasCameraDetail => !string.IsNullOrWhiteSpace(_cameraDetailText);

    private void InitializeCameraWorkflow()
    {
        UpdateCameraConnectionText();

        _cameraDeviceService.DeviceConnected += OnCameraDeviceConnected;
        _cameraDeviceService.DeviceDisconnected += OnCameraDeviceDisconnected;
        PropertyChanged += OnCameraImportPropertyChanged;
    }

    private void DisposeCameraWorkflow()
    {
        PropertyChanged -= OnCameraImportPropertyChanged;
        try
        {
            _cameraDeviceService.DeviceConnected -= OnCameraDeviceConnected;
            _cameraDeviceService.DeviceDisconnected -= OnCameraDeviceDisconnected;
            _cameraDeviceService.Dispose();
        }
        catch (Exception exception)
        {
            Trace.WriteLine($"Photo Organizer camera service disposal failed: {exception}");
        }
    }

    private void OnCameraDeviceConnected(CameraDeviceInfo info) =>
        PostUiTask("カメラ接続処理", () => { HandleCameraConnected(info); return Task.CompletedTask; });

    private void OnCameraDeviceDisconnected(string deviceId) =>
        PostUiTask("カメラ切断処理", () => HandleCameraDisconnectedAsync(deviceId));

    /// <summary>Test seam: InvokeHandleCameraConnected runs the same handler synchronously.</summary>
    internal void InvokeHandleCameraConnected(CameraDeviceInfo info) => HandleCameraConnected(info);

    internal void InvokeHandleCameraDisconnected(string deviceId) =>
        HandleCameraDisconnectedAsync(deviceId).GetAwaiter().GetResult();

    // Connecting a camera never starts an import on its own: the camera auto-import
    // feature was removed. The connection only enables importing from the camera
    // source; the import starts when the user presses the shared start button.
    private void HandleCameraConnected(CameraDeviceInfo info)
    {
        if (_disposed) return;

        _connectedCameras.RemoveAll(existing => string.Equals(existing.DeviceId, info.DeviceId, StringComparison.Ordinal));
        _connectedCameras.Add(info);
        UpdateCameraConnectionText();
        AppendLog($"カメラ接続: {info.Name} (シリアル: {info.Serial ?? "不明"})");
        // A freshly connected camera is the most likely intent when no SD card is
        // in play. Never steal the source from an active card or a busy workflow.
        if (!HasSelectedSd && !IsBusy)
        {
            ApplyImportSource(camera: true);
        }
        RaiseCameraCommandState();
    }

    private async Task HandleCameraDisconnectedAsync(string deviceId)
    {
        if (_disposed) return;

        var removed = _connectedCameras.FirstOrDefault(
            device => string.Equals(device.DeviceId, deviceId, StringComparison.Ordinal));
        _connectedCameras.RemoveAll(device => string.Equals(device.DeviceId, deviceId, StringComparison.Ordinal));

        if (removed is not null)
        {
            AppendLog($"カメラ切断: {removed.Name}");
        }

        if (string.Equals(_activeCameraImportDeviceId, deviceId, StringComparison.Ordinal))
        {
            AppendLog("取り込み中のカメラが切断されました。次回は最初から転送し直します（保存先の重複排除で二重登録は防がれます）。");
            try
            {
                _importCancellation?.Cancel();
            }
            catch (Exception exception)
            {
                ReportOperationFailure("カメラ取り込みキャンセル", exception);
            }
        }

        UpdateCameraConnectionText();
        RaiseCameraCommandState();
        await Task.CompletedTask.ConfigureAwait(true);
    }

    private void UpdateCameraConnectionText()
    {
        if (!CameraImportAvailable)
        {
            CameraStatusText = "カメラ: 未対応";
            CameraDetailText = string.Empty;
            return;
        }

        if (_connectedCameras.Count == 0)
        {
            if (!_isProcessing)
            {
                // Keep the last result/failure text visible after the camera is unplugged.
                CameraStatusText = "カメラ: 未接続";
            }
            return;
        }

        CameraStatusText = $"カメラ: 接続中 {string.Join("、", _connectedCameras.Select(device => device.Name))}";
    }

    private void OnCameraImportPropertyChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(IsBusy)) return;
        if (IsBusy) return;

        // CanImportFromCamera depends on IsBusy; re-evaluate it when busy is released.
        RaiseCameraCommandState();
    }

    private void RaiseCameraCommandState()
    {
        OnPropertyChanged(nameof(HasConnectedCameras));
        OnPropertyChanged(nameof(CanImportFromCamera));
    }

    /// <summary>The single「取り込み開始」button: runs the import for the selected source.</summary>
    public async Task StartSelectedImportAsync()
    {
        if (IsCameraImportSource)
        {
            await StartCameraImportAsync().ConfigureAwait(true);
            return;
        }

        await StartImportAsync().ConfigureAwait(true);
    }

    /// <summary>Manual entry point behind the「カメラから取り込む」button.</summary>
    public async Task StartCameraImportAsync()
    {
        if (_disposed || IsBusy || _connectedCameras.Count == 0) return;
        if (string.IsNullOrWhiteSpace(DestinationPath)) return;

        // Same rule as the SD card path: no event name, no import. The user is asked
        // for input instead of falling back to a hidden default.
        if (string.IsNullOrWhiteSpace(EventName))
        {
            const string prompt = "イベント名を入力してください";
            CameraDetailText = prompt;
            AppendLog($"カメラ取り込みを開始できません: {prompt}");
            return;
        }

        var device = _connectedCameras[0];
        await RunCameraImportAsync(device, EventName.Trim()).ConfigureAwait(true);
    }

    private string? GetCameraImportValidationMessage(string eventName)
    {
        if (string.IsNullOrWhiteSpace(DestinationPath))
        {
            return "保存先が未設定です";
        }

        if (!Directory.Exists(DestinationPath))
        {
            return "保存先フォルダが見つかりません";
        }

        if (string.IsNullOrWhiteSpace(eventName))
        {
            // Matches the SD card workflow headline for the same condition.
            return "イベント名を入力してください";
        }

        if (string.IsNullOrWhiteSpace(ImportCoordinator.SanitizeEventName(eventName.Trim())))
        {
            // Matches the SD card input-validation message for the same condition.
            return "イベント名にフォルダ名として使える文字を入力してください。";
        }

        return null;
    }

    private async Task RunCameraImportAsync(CameraDeviceInfo device, string eventName)
    {
        CancellationTokenSource importCancellation;
        string destination;

        lock (_importStartGate)
        {
            if (_disposed || IsBusy) return;
            if (!IsCameraStillConnected(device.DeviceId)) return;

            destination = DestinationPath;
            importCancellation = new CancellationTokenSource();
            _isProcessing = true;
            _importCancellation = importCancellation;
            _activeCameraImportDeviceId = device.DeviceId;
        }

        var failed = false;
        var failureMessage = string.Empty;
        try
        {
            ClearCompletion();
            RaiseCommandState();
            RaiseCameraCommandState();
            CameraDetailText = $"{device.Name} から取り込んでいます";
            SetProgressState("カメラのカタログを取得中…", indeterminate: true);
            AppendLog($"カメラ取り込み開始: {device.Name}");

            var validationMessage = GetCameraImportValidationMessage(eventName);
            if (validationMessage is not null)
            {
                failed = true;
                failureMessage = validationMessage;
                AppendLog($"カメラ取り込み中止: {validationMessage}");
                return;
            }

            IReadOnlyList<CameraItem> catalog;
            try
            {
                catalog = await _cameraDeviceService
                    .GetCatalogAsync(device.DeviceId, importCancellation.Token)
                    .ConfigureAwait(true);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception exception)
            {
                failed = true;
                failureMessage = "カメラのカタログを取得できませんでした。接続を確認してください。";
                AppendLog($"カメラカタログ取得失敗: {exception.Message}");
                return;
            }

            if (_disposed) return;
            importCancellation.Token.ThrowIfCancellationRequested();
            AppendLog($"カタログ取得: {catalog.Count} 件");

            var deviceKey = device.DeviceKey;
            var stagingStore = ResolveCameraStagingStore();
            var deviceRoot = stagingStore.GetDeviceRoot(deviceKey);

            // Interrupted batch roots are never reused, but staging is only a temporary copy
            // of camera originals. Import start is the one moment no transfer of this device
            // can be in flight (this import itself has not created its batch roots yet), so
            // abandoned residue is swept here instead of filling the internal drive. Cleanup
            // failure never blocks the import: the free-space check remains the real gate.
            try
            {
                var cleanup = await Task.Run(
                    () => stagingStore.CleanupAbandonedBatches(deviceRoot),
                    importCancellation.Token).ConfigureAwait(true);
                if (cleanup.DeletedBatches > 0)
                {
                    AppendLog($"ステージング残滓を削除: 中断したバッチ {cleanup.DeletedBatches} 件");
                }
                if (cleanup.Failures > 0)
                {
                    AppendLog($"警告: ステージング残滓の一部を削除できませんでした ({cleanup.Failures} 件)。場所: {deviceRoot}");
                }
            }
            catch (Exception exception)
            {
                AppendLog($"警告: ステージング残滓の削除に失敗しました: {exception.Message}");
            }

            // No original hash is available over USB/MTP, so neither a persistent import
            // ledger nor same-name/same-size staging residue can prove an item was already
            // imported. Both mechanisms are gone: everything supported is transferred every
            // time, and the library's SHA-256 deduplication is the only dedup layer. The
            // tradeoff (re-reading the camera on reconnect) is accepted deliberately.
            var planner = new CameraImportPlanner(_classifier, CameraMaxBatchBytes);
            var plan = await Task.Run(
                () => planner.Plan(deviceRoot, catalog),
                importCancellation.Token).ConfigureAwait(true);
            foreach (var warning in plan.Warnings.Take(5)) AppendLog($"警告: {warning}");
            if (plan.SkippedUnsupported > 0)
            {
                AppendLog($"対象外の形式をスキップ: {plan.SkippedUnsupported} 件");
            }
            if (plan.SkippedUnusable > 0)
            {
                AppendLog($"不正または処理できない項目をスキップ: {plan.SkippedUnusable} 件");
            }

            var totalPlanned = plan.Batches.Sum(batch => batch.Items.Count);
            if (totalPlanned == 0)
            {
                var empty = catalog.Count == 0
                    ? "対応する写真・動画はありません"
                    : $"対応する写真・動画はありません (対象外 {plan.SkippedUnsupported} 件 / 不正 {plan.SkippedUnusable} 件)";
                CameraDetailText = empty;
                SetProgressState("待機中");
                AppendLog($"カメラ取り込み: {empty}");
                return;
            }

            var coordinator = CameraImportCoordinatorOverride ?? _coordinator;
            var fullSyncUnsupported = false;
            const string fullSyncWarning = "保存先が完全同期（F_FULLFSYNC）非対応のため、fsync までの書き出しで検証しました。デバイスへの書き込み完了は保存先ストレージに依存します。";
            var copiedTotal = 0;
            var existingTotal = 0;
            var failedTotal = 0;
            var lastBasePath = string.Empty;
            var transferredCount = 0;
            var transferTotalOverall = Math.Max(1, totalPlanned);
            // One import must land in one event folder even when the transfer is split
            // into byte-limited batches, each of which is a separate ImportAsync run.
            // The key is NOT resolved before the dedup pass: a batch holding only
            // already-backed-up photos contributes nothing new, so its capture dates
            // must never reach the folder name. Instead the first batch whose dedup
            // leaves new copy candidates resolves its key inside ImportAsync from the
            // pending files alone (EXIF first, restored camera mtime fallback), reports
            // it back on the result after the final verification succeeds, and that
            // key is pinned for every following batch of this import. Deriving a key
            // per batch instead splits one event across multiple date folders (the
            // real-hardware failure with 478 files across two days). Cameras whose
            // catalog ordering disagrees wildly with the EXIF ordering (broken clocks)
            // can deviate: the pinned key is then the oldest of the first batch with
            // new copies, not of the whole import.
            string? cameraEventDateKey = null;

            foreach (var batch in plan.Batches)
            {
                if (_disposed) return;
                importCancellation.Token.ThrowIfCancellationRequested();

                // Every batch gets a fresh, dedicated staging root: residue from interrupted
                // runs of any batch or execution is never scanned, reused, or deleted.
                string batchRoot;
                try
                {
                    batchRoot = stagingStore.CreateBatchRoot(deviceRoot);
                }
                catch (Exception exception)
                {
                    failed = true;
                    failureMessage = "ステージング領域を確保できませんでした。";
                    AppendLog($"ステージング確保失敗: {exception.Message}");
                    return;
                }

                // Re-plan this batch's items against the fresh root. The grouping is identical
                // to the outer plan (same deterministic order, same byte limit), so exactly one
                // batch comes back; anything else means the planner changed underneath us.
                CameraImportPlan batchPlan;
                try
                {
                    batchPlan = await Task.Run(
                        () => planner.Plan(batchRoot, batch.Items.Select(item => item.Item).ToArray()),
                        importCancellation.Token).ConfigureAwait(true);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception exception)
                {
                    failed = true;
                    failureMessage = "転送計画の作成に失敗しました。";
                    AppendLog($"バッチ計画失敗: {exception.Message}");
                    return;
                }

                if (batchPlan.Batches.Count != 1 || batchPlan.Batches[0].Items.Count != batch.Items.Count)
                {
                    failed = true;
                    failureMessage = "転送計画の一貫性を確認できませんでした。安全のため中断しました。";
                    AppendLog("カメラ取り込み中止: バッチ再計画が元の計画と一致しません。");
                    return;
                }

                var batchItems = batchPlan.Batches[0].Items;
                if (!IsCameraStillConnected(device.DeviceId))
                {
                    failed = true;
                    failureMessage = "カメラが切断されました。接続し直すと最初から転送し直します。";
                    AppendLog("カメラ取り込み中止: カメラが切断されました。");
                    return;
                }

                var remainingBytes = batchItems.Sum(item => item.Item.Size);
                if (!await HasStagingSpaceAsync(deviceRoot, remainingBytes).ConfigureAwait(true))
                {
                    failed = true;
                    failureMessage = "カメラ転送用の一時領域が不足しています。内蔵ストレージの空きを増やしてからやり直してください。";
                    AppendLog($"カメラ取り込み中止: ステージングの空き容量不足。転送用一時領域 (必要: 残り {remainingBytes / 1048576} MiB 超): {deviceRoot}");
                    return;
                }

                var batchFailed = false;
                foreach (var plannedItem in batchItems)
                {
                    if (_disposed) return;
                    importCancellation.Token.ThrowIfCancellationRequested();
                    if (!IsCameraStillConnected(device.DeviceId))
                    {
                        failed = true;
                        failureMessage = "カメラが切断されました。接続し直すと最初から転送し直します。";
                        AppendLog("カメラ取り込み中止: 転送中にカメラが切断されました。");
                        return;
                    }

                    transferredCount++;
                    SetProgressState(
                        $"カメラから転送中 {transferredCount}/{transferTotalOverall}",
                        transferredCount,
                        transferTotalOverall);

                    var item = plannedItem.Item;
                    var partialPath = stagingStore.CreatePartialPath(batchRoot);
                    var timeout = GetCameraTransferTimeout(item.Size);
                    using var transferTimeout = CancellationTokenSource.CreateLinkedTokenSource(importCancellation.Token);
                    transferTimeout.CancelAfter(timeout);

                    CameraDownloadResult download;
                    try
                    {
                        download = await _cameraDeviceService.DownloadAsync(
                            device.DeviceId,
                            item.ItemId,
                            batchRoot,
                            Path.GetFileName(partialPath),
                            transferTimeout.Token).ConfigureAwait(true);
                    }
                    catch (OperationCanceledException) when (!importCancellation.IsCancellationRequested)
                    {
                        failed = true;
                        failureMessage = $"{item.Name} の転送がタイムアウトしました。カメラの接続を確認してやり直してください。";
                        AppendLog($"転送タイムアウト: {item.RelativePath}");
                        batchFailed = true;
                        break;
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception exception)
                    {
                        failed = true;
                        failureMessage = $"{item.Name} をカメラから転送できませんでした。接続を確認してやり直してください。";
                        AppendLog($"転送失敗: {item.RelativePath} / {exception.Message}");
                        batchFailed = true;
                        break;
                    }

                    if (!string.Equals(
                            PathSafety.Normalize(download.FilePath),
                            PathSafety.Normalize(partialPath),
                            _storageSessions.PathComparison))
                    {
                        failed = true;
                        failureMessage = "カメラヘルパーが想定外の場所にファイルを書き出しました。安全のため中断しました。";
                        AppendLog($"転送失敗: ヘルパー出力先が不正 ({download.FilePath})");
                        batchFailed = true;
                        break;
                    }

                    long actualSize;
                    try
                    {
                        actualSize = new FileInfo(partialPath).Length;
                    }
                    catch (Exception exception)
                    {
                        failed = true;
                        failureMessage = "転送したファイルを確認できませんでした。";
                        AppendLog($"転送確認失敗: {item.RelativePath} / {exception.Message}");
                        batchFailed = true;
                        break;
                    }

                    if (actualSize <= 0 || actualSize != item.Size || download.Size != item.Size)
                    {
                        failed = true;
                        failureMessage = $"{item.Name} の転送サイズが一致しませんでした。カメラの接続を確認してやり直してください。";
                        AppendLog($"転送サイズ不一致: {item.RelativePath} (期待 {item.Size} / 実際 {actualSize})");
                        batchFailed = true;
                        break;
                    }

                    if (!stagingStore.TryFinalizePartial(partialPath, plannedItem.StagingPath, item.Size, item.Modified, item.Created))
                    {
                        failed = true;
                        failureMessage = "ステージングへの配置に失敗しました。ステージング領域の状態を確認してください。";
                        AppendLog($"ステージング配置失敗: {item.RelativePath}");
                        batchFailed = true;
                        break;
                    }
                }

                if (batchFailed) return;

                var batchReady = batchItems.All(IsVerifiedStagedFilePresent);
                if (!batchReady)
                {
                    failed = true;
                    failureMessage = "転送済みファイルの確認に失敗しました。ステージング領域の状態を確認してください。";
                    AppendLog("カメラ取り込み中止: バッチの転送が揃いませんでした。");
                    return;
                }

                ScanSessionResult scan;
                try
                {
                    scan = await Task.Run(
                        () => coordinator.ScanStagedCameraFolder(batchRoot, importCancellation.Token),
                        importCancellation.Token).ConfigureAwait(true);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception exception)
                {
                    failed = true;
                    failureMessage = "ステージングのスキャンに失敗しました。";
                    AppendLog($"ステージングスキャン失敗: {exception.Message}");
                    return;
                }

                if (!scan.IsReady || scan.Session is null)
                {
                    failed = true;
                    failureMessage = "ステージングを安全に確認できませんでした。やり直すと最初から転送し直します。";
                    AppendLog($"ステージングスキャン失敗: {scan.Message}");
                    return;
                }

                var session = scan.Session;

                var progress = new Progress<ImportProgress>(update =>
                {
                    if (_disposed) return;
                    try
                    {
                        ApplyImportProgress(update);
                    }
                    catch (Exception exception)
                    {
                        Trace.WriteLine($"Photo Organizer camera progress update failed: {exception}");
                    }
                });

                ImportRunResult result;
                try
                {
                    // The coordinator import starts with a synchronous destination-library scan
                    // (minutes on a NAS) before its first await. It must run off the UI thread,
                    // exactly like the SD card import path.
                    result = await Task.Run(
                        () => coordinator.ImportAsync(
                            session,
                            destination,
                            eventName,
                            progress,
                            importCancellation.Token,
                            cameraEventDateKey),
                        importCancellation.Token).ConfigureAwait(true);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception exception)
                {
                    failed = true;
                    failureMessage = "保存先へのコピー中にエラーが発生しました。やり直すと最初から転送し直します。";
                    AppendLog($"カメラ取り込み失敗: {exception.Message}");
                    return;
                }

                if (_disposed) return;
                copiedTotal += result.Summary.Copied;
                existingTotal += result.Summary.SkippedAlreadyBackedUp;
                failedTotal += result.Summary.Failed;
                var batchFlushOnly = result.IsSafeToReuse && result.Verification?.FullSyncUnsupported == true;
                foreach (var warning in result.Summary.Warnings)
                {
                    // Report the structured durability result once, independently of the summary warnings.
                    if (batchFlushOnly && warning.StartsWith("保存先が完全同期（F_FULLFSYNC）非対応", StringComparison.Ordinal)) continue;
                    AppendLog($"警告: {warning}");
                }
                if (batchFlushOnly && !fullSyncUnsupported) AppendLog($"警告: {fullSyncWarning}");
                fullSyncUnsupported |= batchFlushOnly;
                foreach (var error in result.Summary.Errors.Take(5)) AppendLog($"エラー: {error}");

                if (!result.IsSafeToReuse)
                {
                    failed = true;
                    failureMessage = "保存先へのコピーまたは最終検証を完了できませんでした。やり直すと最初から転送し直します。保存先の重複は発生しません。";
                    AppendLog($"カメラ取り込み失敗: {result.Message}");
                    return;
                }

                // The date is pinned only after this batch's final verification succeeded,
                // and only when the batch actually had new copy candidates: a
                // duplicates-only batch must neither key the event folder nor replace
                // the completion-text path of the batch that really copied new media.
                if (result.EventDateKey is not null)
                {
                    cameraEventDateKey ??= result.EventDateKey;
                    if (!string.IsNullOrWhiteSpace(result.Summary.BasePath)) lastBasePath = result.Summary.BasePath;
                }

                var deleteFailures = await Task.Run(
                    () => session.Files.Where(file => !stagingStore.TryDeleteStagedFile(file)).ToArray(),
                    importCancellation.Token).ConfigureAwait(true);
                foreach (var file in deleteFailures)
                {
                    AppendLog($"警告: 検証済みファイルをステージングから削除できませんでした: {file}");
                }
            }

            if (_disposed) return;
            var summary = $"コピー {copiedTotal} / 既存一致 {existingTotal} / 失敗 {failedTotal} / 対象外 {plan.SkippedUnsupported} 件 / 不正 {plan.SkippedUnusable} 件";
            var completion = string.IsNullOrWhiteSpace(lastBasePath)
                ? $"新規コピーなし・既存コピーを検証済み。{summary}"
                : $"{summary}、保存先 {lastBasePath}";
            CameraDetailText = fullSyncUnsupported
                ? $"前回の取り込み: {completion}。{fullSyncWarning}"
                : $"前回の取り込み: {completion}";
            SetProgressState("カメラ取り込み完了");
            AppendLog($"カメラ取り込み完了: {completion}");
        }
        catch (OperationCanceledException)
        {
            if (_disposed) return;
            failed = true;
            failureMessage = "カメラ取り込みをキャンセルしました。やり直すと最初から転送し直します。";
            CameraDetailText = string.Empty;
            SetProgressState("カメラ取り込みキャンセル");
            AppendLog("カメラ取り込みをキャンセルしました。中断したバッチのファイルは再利用されず、次回は最初から転送し直します。");
        }
        catch (Exception exception)
        {
            if (_disposed)
            {
                Trace.WriteLine($"Photo Organizer camera import failed after disposal: {exception}");
                return;
            }

            failed = true;
            failureMessage = "カメラ取り込み中に予期しないエラーが発生しました。やり直すと最初から転送し直します。";
            CameraDetailText = string.Empty;
            SetProgressState("カメラ取り込み失敗");
            AppendLog($"カメラ取り込み失敗（予期しないエラー）: {exception.Message}");
        }
        finally
        {
            lock (_importStartGate)
            {
                if (ReferenceEquals(_importCancellation, importCancellation))
                {
                    _importCancellation = null;
                    _isProcessing = false;
                }
                _activeCameraImportDeviceId = null;
            }

            importCancellation.Dispose();

            if (failed && !string.IsNullOrWhiteSpace(failureMessage) && !_disposed)
            {
                CameraDetailText = failureMessage;
            }

            if (!_disposed)
            {
                UpdateCameraConnectionText();
                RaiseCommandState();
                RaiseCameraCommandState();
            }
        }
    }

    private bool IsCameraStillConnected(string deviceId) =>
        _connectedCameras.Any(device => string.Equals(device.DeviceId, deviceId, StringComparison.Ordinal));

    private bool IsVerifiedStagedFilePresent(CameraPlannedItem plannedItem)
    {
        try
        {
            var info = new FileInfo(plannedItem.StagingPath);
            return info.Exists && info.Length == plannedItem.Item.Size;
        }
        catch
        {
            return false;
        }
    }

    private async Task<bool> HasStagingSpaceAsync(string deviceRoot, long neededBytes)
    {
        return await Task.Run(() =>
        {
            try
            {
                var fullRoot = Path.GetFullPath(deviceRoot);
                var drive = new DriveInfo(Path.GetPathRoot(fullRoot) ?? fullRoot);
                return drive.AvailableFreeSpace >= neededBytes + CameraStagingHeadroomBytes;
            }
            catch
            {
                // When the free space cannot be measured, do not gamble with a large USB transfer.
                return false;
            }
        }).ConfigureAwait(true);
    }

    private static TimeSpan GetCameraTransferTimeout(long sizeBytes)
    {
        var seconds = Math.Max(1.0, (double)sizeBytes / CameraTransferFloorBytesPerSecond) * 3.0 + 30.0;
        var timeout = TimeSpan.FromSeconds(seconds);
        if (timeout < CameraTransferMinimumTimeout) return CameraTransferMinimumTimeout;
        if (timeout > CameraTransferMaximumTimeout) return CameraTransferMaximumTimeout;
        return timeout;
    }

    private CameraStagingStore ResolveCameraStagingStore() =>
        _cameraStagingStore ??= new CameraStagingStore();
}
