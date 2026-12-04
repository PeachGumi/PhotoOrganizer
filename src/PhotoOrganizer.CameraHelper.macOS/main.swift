// photoorganizer-camera-helper: ImageCaptureCore による PTP/MTP カメラ読み取り専用ヘルパー。
//
// プロトコルは docs/CAMERA_IMPORT.md (設計メモ「ヘルパー プロトコル」) に従う JSON Lines。
// カメラ上のファイルを削除・変更する API (requestDeleteFiles / deleteFiles /
// ICDeleteAfterSuccessfulDownload 等) は一切呼ばない。
//
// スレッド構成:
//   - ICC デリゲートとコマンド処理はメインスレッド (RunLoop) で直列化する。
//   - stdin 読み取りだけ別スレッドで行い、ロック付きキュー経由でメイン RunLoop へ渡す。
//   - stdout はメインスレッドからのみ書き、1行1JSONを無バッファで flush する。
//
// 補足: ICDeviceBrowser の contents/control authorization API は IC_UNAVAILABLE(macos)
// (iOS 14.0+ のみ) であり macOS では利用できない。よって macOS では明示的な許可要求は行えず、
// 拒否時の notAuthorized は macOS 実機では基本的に発生しない (コードは契約上予約済み)。

import Foundation
import ImageCaptureCore

// MARK: - 出力

/// stdout への1行JSON出力。常にメインスレッドから呼ぶこと。
func emit(_ object: [String: Any]) {
    guard let data = try? JSONSerialization.data(withJSONObject: object, options: [.sortedKeys]),
          let line = String(data: data, encoding: .utf8) else {
        fputs("{\"type\":\"log\",\"message\":\"emit: serialization failure\"}\n", stdout)
        return
    }
    fputs(line + "\n", stdout)
}

func emitError(requestId: Any?, code: String, message: String) {
    var object: [String: Any] = ["type": "error", "code": code, "message": message]
    if let requestId = requestId {
        object["requestId"] = requestId
    } else {
        object["requestId"] = NSNull()
    }
    emit(object)
}

func logLine(_ message: String) {
    emit(["type": "log", "message": message])
}

// MARK: - JSON ユーティリティ

let isoFormatter: ISO8601DateFormatter = {
    let formatter = ISO8601DateFormatter()
    formatter.formatOptions = [.withInternetDateTime]
    formatter.timeZone = TimeZone(identifier: "UTC")
    return formatter
}()

func isoString(_ date: Date?) -> Any {
    guard let date = date else { return NSNull() }
    return isoFormatter.string(from: date)
}

func transportString(_ device: ICDevice) -> String {
    if device.transportType == ICDeviceTransport.transportTypeUSB.rawValue {
        return "usb"
    }
    if device.transportType == ICDeviceTransport.transportTypeMassStorage.rawValue {
        return "massStorage"
    }
    if device.transportType == ICDeviceTransport.transportTypeTCPIP.rawValue {
        return "network"
    }
    return "other"
}

func deviceIdentifier(_ device: ICDevice) -> String {
    if let uuid = device.uuidString, !uuid.isEmpty {
        return uuid
    }
    if let persistent = device.persistentIDString, !persistent.isEmpty {
        return persistent
    }
    return "device-\(ObjectIdentifier(device).hashValue)"
}

// MARK: - リクエストモデル

enum RequestKind {
    case catalog
    case download(itemId: String, directory: String, fileName: String)
}

struct PendingRequest {
    let requestId: Any
    let deviceId: String
    let kind: RequestKind
    var completed = false
}

// MARK: - デバイス状態

final class DeviceState {
    let device: ICCameraDevice
    let deviceId: String
    var sessionOpen = false
    var contentCatalogReady = false
    /// itemId -> ICCameraFile (カタログ応答時点のスナップショット)。
    var itemIndex: [String: ICCameraFile] = [:]

    init(device: ICCameraDevice, deviceId: String) {
        self.device = device
        self.deviceId = deviceId
    }
}

// MARK: - アイテム走査

enum CameraTreeWalker {
    /// parentFolder をたどったパスを '/' 区切りで返す (先頭スラッシュなし)。
    static func path(of item: ICCameraItem) -> String {
        var components: [String] = []
        if let name = item.name, !name.isEmpty {
            components.append(name)
        }
        var folder = item.parentFolder
        while let current = folder {
            if let name = current.name, !name.isEmpty {
                components.insert(name, at: 0)
            }
            folder = current.parentFolder
        }
        return components.joined(separator: "/")
    }

    /// mediaFiles を優先し、無ければ contents を再帰して ICCameraFile を列挙する。
    static func files(of device: ICCameraDevice) -> [ICCameraFile] {
        if let mediaFiles = device.mediaFiles {
            return mediaFiles.compactMap { $0 as? ICCameraFile }
        }
        guard let contents = device.contents else { return [] }
        var result: [ICCameraFile] = []
        var stack: [ICCameraItem] = contents
        while let item = stack.popLast() {
            if let file = item as? ICCameraFile {
                result.append(file)
            } else if let folder = item as? ICCameraFolder, let children = folder.contents {
                stack.append(contentsOf: children)
            }
        }
        return result
    }
}

// MARK: - ダウンロードデリゲート

/// requestDownloadFile の downloadDelegate / didDownloadSelector 用。
final class DownloadTarget: NSObject, ICCameraDeviceDownloadDelegate {
    private weak var engine: HelperEngine?
    private let requestId: Any

    init(engine: HelperEngine, requestId: Any) {
        self.engine = engine
        self.requestId = requestId
    }

    @objc(didDownloadFile:error:options:contextInfo:)
    func didDownloadFile(_ file: ICCameraFile, error: Error?, options: [String: Any], contextInfo: UnsafeMutableRawPointer?) {
        engine?.downloadDidFinish(requestId: requestId, error: error as NSError?, options: options)
    }
}

// MARK: - エンジン本体

final class HelperEngine: NSObject, ICDeviceBrowserDelegate, ICCameraDeviceDelegate {
    private let browser = ICDeviceBrowser()
    private var devices: [String: DeviceState] = [:]
    private var queue: [PendingRequest] = []
    private var active: PendingRequest?
    private var activeDownloadTarget: DownloadTarget?
    private let catalogTimeoutSeconds: TimeInterval = 90
    /// ダウンロードの進捗停滞を監視するポーリングタイマ (開始・カタログ待ち・転送停滞を一本で管理)。
    private var watchdogTimer: Timer?
    /// 親プロセス消失を検知するタイマ (stdin が EOF しない経路の保険)。
    private var parentWatchTimer: Timer?

    // MARK: 起動

    func start() {
        browser.delegate = self
        // browsedDeviceTypeMask は「カメラ | ローカル」のビットマスク。
        // NS_ENUM インポートのため rawValue 同士を整数で合成する。値は ICDevice.h の
        // 固定公開値 (camera=0x1, local=0x100)。
        // 読み取り専用ポリシーとして USB/FireWire 直結 (local) のみをブラウズし、
        // ネットワーク共有 (shared=0x200) / Bonjour (0x400) / Bluetooth (0x800) は含めない。
        let maskBits: UInt = ICDeviceTypeMask.camera.rawValue |
            ICDeviceLocationTypeMask.local.rawValue
        browser.browsedDeviceTypeMask = ICDeviceTypeMask(rawValue: maskBits) ?? ICDeviceTypeMask.camera
        browser.start()
        emit(["type": "ready", "version": "1"])
        // 親消失検知: 通常は親の終了で stdin パイプが閉じ EOF になるが、パイプの複製が
        // 残る経路では EOF しない。親が死ぬと getppid() は 1 (launchd) に変わるので、
        // それを検知して EOF と同じ shutdown 経路に入る。子プロセスの孤児化を防ぐ。
        parentWatchTimer = Timer.scheduledTimer(withTimeInterval: 1.0, repeats: true) { [weak self] _ in
            guard let self = self, !self.exiting else { return }
            if getppid() == 1 {
                logLine("parent process gone; shutting down")
                self.notifyStdinEOF()
            }
        }
    }

    // MARK: stdin EOF / 終了処理

    func notifyStdinEOF() {
        // 残リクエストを畳んでからセッションを閉じて終了する。
        if let current = active, !current.completed {
            completeActive(code: "badRequest", message: "stdin closed while request in flight")
        }
        while !queue.isEmpty {
            let pending = queue.removeFirst()
            emitError(requestId: pending.requestId, code: "badRequest", message: "stdin closed before request started")
        }
        closeAllSessionsAndExit()
    }

    private var exiting = false

    private func closeAllSessionsAndExit() {
        guard !exiting else { return }
        exiting = true
        var opened = 0
        for state in devices.values where state.sessionOpen {
            state.device.delegate = nil
            state.device.requestCloseSession()
            opened += 1
        }
        browser.stop()
        // セッション close 完了を待たず、OS 側に掴まれたまま固まるのを避けて短い猶予で終了する。
        let delay: TimeInterval = opened > 0 ? 2.0 : 0.1
        DispatchQueue.main.asyncAfter(deadline: .now() + delay) {
            exit(0)
        }
    }

    // MARK: ICDeviceBrowserDelegate

    func deviceBrowser(_ browser: ICDeviceBrowser, didAdd device: ICDevice, moreComing: Bool) {
        guard let camera = device as? ICCameraDevice else {
            return // スキャナ等は報告しない。
        }
        let id = deviceIdentifier(camera)
        let state = DeviceState(device: camera, deviceId: id)
        camera.delegate = self
        devices[id] = state
        emit([
            "type": "deviceAdded",
            "deviceId": id,
            "name": camera.name ?? "",
            "serial": camera.serialNumberString ?? NSNull(),
            "persistentId": camera.persistentIDString ?? NSNull(),
            "transport": transportString(camera),
            "usbVendorId": camera.usbVendorID,
            "usbProductId": camera.usbProductID,
        ])
    }

    func deviceBrowser(_ browser: ICDeviceBrowser, didRemove device: ICDevice, moreGoing: Bool) {
        let id = deviceIdentifier(device)
        emit(["type": "deviceRemoved", "deviceId": id])
        deviceDidGoAway(deviceId: id)
    }

    // MARK: ICDeviceDelegate (必須)

    func device(_ device: ICDevice, didCloseSessionWithError error: Error?) {
        let id = deviceIdentifier(device)
        if let state = devices[id] {
            state.sessionOpen = false
            state.contentCatalogReady = false
        }
        if let current = active, !current.completed, current.deviceId == id {
            completeActive(code: "sessionFailed", message: "camera session closed: \(error?.localizedDescription ?? "unknown")")
        }
    }

    func didRemove(_ device: ICDevice) {
        let id = deviceIdentifier(device)
        emit(["type": "deviceRemoved", "deviceId": id])
        deviceDidGoAway(deviceId: id)
    }

    func device(_ device: ICDevice, didOpenSessionWithError error: Error?) {
        let id = deviceIdentifier(device)
        guard let state = devices[id] else { return }
        if let error = error {
            state.sessionOpen = false
            if let current = active, !current.completed, current.deviceId == id {
                completeActive(code: "sessionFailed", message: error.localizedDescription)
            }
            return
        }
        state.sessionOpen = true
        logLine("session opened on \(id)")
    }

    // MARK: ICCameraDeviceDelegate

    func cameraDevice(_ camera: ICCameraDevice, didAdd items: [ICCameraItem]) {}
    func cameraDevice(_ camera: ICCameraDevice, didRemove items: [ICCameraItem]) {}
    func cameraDevice(_ camera: ICCameraDevice, didReceiveThumbnail thumbnail: CGImage?, for item: ICCameraItem, error: Error?) {}
    func cameraDevice(_ camera: ICCameraDevice, didReceiveMetadata metadata: [AnyHashable: Any]?, for item: ICCameraItem, error: Error?) {}
    func cameraDevice(_ camera: ICCameraDevice, didRenameItems items: [ICCameraItem]) {}
    func cameraDeviceDidChangeCapability(_ camera: ICCameraDevice) {}
    func cameraDevice(_ camera: ICCameraDevice, didReceivePTPEvent eventData: Data) {}

    func deviceDidBecomeReady(withCompleteContentCatalog device: ICCameraDevice) {
        let id = deviceIdentifier(device)
        guard let state = devices[id] else { return }
        state.contentCatalogReady = true
        logLine("complete content catalog ready on \(id)")
        if let current = active, !current.completed, current.deviceId == id {
            if case .catalog = current.kind {
                finishCatalog(request: current, state: state)
            }
        }
    }

    func cameraDeviceDidRemoveAccessRestriction(_ device: ICDevice) {}
    func cameraDeviceDidEnableAccessRestriction(_ device: ICDevice) {}

    // MARK: 切断処理

    private func deviceDidGoAway(deviceId: String) {
        devices.removeValue(forKey: deviceId)
        if let current = active, !current.completed, current.deviceId == deviceId {
            completeActive(code: "deviceGone", message: "device disconnected during request")
        }
        queue = queue.filter { pending in
            if pending.deviceId == deviceId {
                emitError(requestId: pending.requestId, code: "deviceGone", message: "device disconnected before request started")
                return false
            }
            return true
        }
    }

    // MARK: コマンドディスパッチ

    func handleCommandLine(_ line: String) {
        guard let data = line.data(using: .utf8),
              let object = try? JSONSerialization.jsonObject(with: data),
              let dict = object as? [String: Any] else {
            emitError(requestId: nil, code: "badRequest", message: "invalid JSON line")
            return
        }
        guard let cmd = dict["cmd"] as? String else {
            emitError(requestId: dict["requestId"], code: "badRequest", message: "missing cmd")
            return
        }
        guard let requestId = dict["requestId"] else {
            emitError(requestId: nil, code: "badRequest", message: "missing requestId")
            return
        }
        guard let deviceId = dict["deviceId"] as? String, !deviceId.isEmpty else {
            emitError(requestId: requestId, code: "badRequest", message: "missing or invalid deviceId")
            return
        }

        switch cmd {
        case "catalog":
            enqueue(PendingRequest(requestId: requestId, deviceId: deviceId, kind: .catalog))
        case "download":
            guard let itemId = dict["itemId"] as? String, !itemId.isEmpty else {
                emitError(requestId: requestId, code: "badRequest", message: "missing or invalid itemId")
                return
            }
            guard let directory = dict["directory"] as? String, directory.hasPrefix("/") else {
                emitError(requestId: requestId, code: "badRequest", message: "directory must be an absolute path")
                return
            }
            guard let fileName = dict["fileName"] as? String, !fileName.isEmpty,
                  !fileName.contains("/"), fileName != ".", fileName != ".." else {
                emitError(requestId: requestId, code: "badRequest", message: "invalid fileName")
                return
            }
            enqueue(PendingRequest(requestId: requestId, deviceId: deviceId,
                                   kind: .download(itemId: itemId, directory: directory, fileName: fileName)))
        default:
            emitError(requestId: requestId, code: "badRequest", message: "unknown cmd: \(cmd)")
        }
    }

    private func enqueue(_ request: PendingRequest) {
        guard devices[request.deviceId] != nil else {
            emitError(requestId: request.requestId, code: "notFound", message: "unknown deviceId: \(request.deviceId)")
            return
        }
        queue.append(request)
        pumpQueue()
    }

    /// 直列実行: active が無ければ次を開始する。
    private func pumpQueue() {
        guard active == nil, !exiting else { return }
        guard !queue.isEmpty else { return }
        let next = queue.removeFirst()
        guard let state = devices[next.deviceId] else {
            emitError(requestId: next.requestId, code: "deviceGone", message: "device no longer present")
            pumpQueue()
            return
        }
        active = next
        logLine("starting request \(next.requestId) on \(next.deviceId)")

        switch next.kind {
        case .catalog:
            startCatalog(state: state)
        case .download(let itemId, let directory, let fileName):
            startDownload(state: state, itemId: itemId, directory: directory, fileName: fileName)
        }
    }

    // MARK: catalog

    // MARK: リクエスト監視 (開始 / 停滞タイムアウト)

    /// 転送停滞とみなす無進捗時間。カメラ転送の途中で止まったとき、
    /// キュー全体が永久に塞がれるのを防ぐ。通常速度であれば間に合う余裕を持たせる。
    private let stallTimeoutSeconds: TimeInterval = 45

    private func startWatchdog() {
        watchdogTimer?.invalidate()
        // active 開始時刻と進捗ベースラインは呼び出し側が設定済みの前提。
        watchdogTimer = Timer.scheduledTimer(withTimeInterval: 1.0, repeats: true) { [weak self] _ in
            self?.checkActiveWatchdog()
        }
    }

    /// 1秒ごとの監視: catalog は開始からの総時間、download は出力ファイルの成長停滞を見る。
    private func checkActiveWatchdog() {
        guard let current = active, !current.completed else { return }
        let now = Date()
        switch current.kind {
        case .catalog:
            if now.timeIntervalSince(activeStartedAt) >= catalogTimeoutSeconds {
                completeActive(code: "timeout", message: "content catalog not ready within \(Int(catalogTimeoutSeconds))s")
            }
        case .download(_, let directory, let fileName):
            let size = transferOutputSize(directory: directory, fileName: fileName)
            if size >= 0, size != lastTransferSize {
                lastTransferSize = size
                lastTransferProgressAt = now
                return
            }
            if size >= 0, now.timeIntervalSince(lastTransferProgressAt) < stallTimeoutSeconds {
                return
            }
            if size < 0, now.timeIntervalSince(activeStartedAt) < stallTimeoutSeconds {
                // 出力ファイルがまだ現れていない (セッション確立中等)。猶予内は待つ。
                return
            }
            // 停滞: SDK の cancelDownload にキャンセルを委ね、既存の timeout で失敗確定する。
            // キャンセル完了の didDownloadFile は completed 済みなので二重応答にならない。
            if let state = devices[current.deviceId] {
                state.device.cancelDownload()
            }
            completeActive(code: "timeout", message: "download stalled (no progress for \(Int(stallTimeoutSeconds))s); cancelled")
        }
    }

    /// ダウンロード出力ファイルの現在サイズ。overwrite=false で別名に逃げた場合も
    /// 開始時刻以降に作られた同名ベースのファイルを拾う。見つからなければ -1。
    private func transferOutputSize(directory: String, fileName: String) -> Int64 {
        let basePath = (directory as NSString).appendingPathComponent(fileName)
        if let attrs = try? FileManager.default.attributesOfItem(atPath: basePath),
           let size = attrs[.size] as? NSNumber {
            return size.int64Value
        }
        let stem = (fileName as NSString).deletingPathExtension
        let ext = (fileName as NSString).pathExtension
        guard let entries = try? FileManager.default.contentsOfDirectory(atPath: directory) else {
            return -1
        }
        var found: Int64 = -1
        for entry in entries where entry.hasPrefix(stem) && (ext.isEmpty || entry.hasSuffix("." + ext)) && entry != fileName {
            let full = (directory as NSString).appendingPathComponent(entry)
            guard let attrs = try? FileManager.default.attributesOfItem(atPath: full),
                  let created = attrs[.creationDate] as? Date,
                  created.timeIntervalSince(activeStartedAt) > -2.0,
                  let size = attrs[.size] as? NSNumber else { continue }
            found = max(found, size.int64Value)
        }
        return found
    }

    private func startCatalog(state: DeviceState) {
        activeStartedAt = Date()
        // 90秒タイムアウト (openSession + 完全カタログ待ちの合計)。ポーリングタイマで監視する。
        startWatchdog()

        if state.sessionOpen {
            if state.contentCatalogReady, let current = active {
                // 既に完全カタログ済みなら即時スナップショットを返す。
                finishCatalog(request: current, state: state)
            }
            // まだ ready でなければ deviceDidBecomeReadyWithCompleteContentCatalog: 待ち。
            return
        }
        state.device.requestOpenSession()
    }

    private func finishCatalog(request: PendingRequest, state: DeviceState) {
        guard !request.completed else { return }
        let files = CameraTreeWalker.files(of: state.device)
        var items: [[String: Any]] = []
        var index: [String: ICCameraFile] = [:]
        var usedIds: Set<String> = []
        for file in files {
            let path = CameraTreeWalker.path(of: file)
            var itemId = path.isEmpty ? (file.name ?? "item-\(ObjectIdentifier(file).hashValue)") : path
            if usedIds.contains(itemId) {
                itemId = "\(itemId)#\(file.ptpObjectHandle)"
            }
            usedIds.insert(itemId)
            index[itemId] = file
            let components = path.split(separator: "/").map(String.init)
            let storageHint: Any = components.count > 1 ? components[0] : NSNull()
            items.append([
                "itemId": itemId,
                "path": path,
                "name": file.name ?? "",
                "size": file.fileSize,
                "created": isoString(file.exifCreationDate ?? file.fileCreationDate ?? file.creationDate),
                "modified": isoString(file.exifModificationDate ?? file.fileModificationDate ?? file.modificationDate),
                "storageHint": storageHint,
            ])
        }
        state.itemIndex = index
        emit([
            "type": "catalog",
            "requestId": request.requestId,
            "deviceId": request.deviceId,
            "items": items,
        ])
        markActiveCompleted()
    }

    /// active リクエストの開始時刻と転送進捗ベースライン (watchdog 用)。
    private var activeStartedAt = Date()
    private var lastTransferSize: Int64 = -1
    private var lastTransferProgressAt = Date()

    // MARK: download

    private func startDownload(state: DeviceState, itemId: String, directory: String, fileName: String) {
        guard let current = active else { return }
        let target = DownloadTarget(engine: self, requestId: current.requestId)
        activeDownloadTarget = target

        // アイテム解決: カタログのスナップショット優先、無ければ現在のツリーから再解決する。
        var file = state.itemIndex[itemId]
        if file == nil {
            for candidate in CameraTreeWalker.files(of: state.device) {
                let path = CameraTreeWalker.path(of: candidate)
                if path == itemId || "\(path)#\(candidate.ptpObjectHandle)" == itemId {
                    file = candidate
                    break
                }
            }
        }
        guard let cameraFile = file else {
            completeActive(code: "notFound", message: "itemId not found on device: \(itemId)")
            return
        }

        if !state.sessionOpen {
            completeActive(code: "sessionFailed", message: "no open session on device")
            return
        }
        var isDir: ObjCBool = false
        guard FileManager.default.fileExists(atPath: directory, isDirectory: &isDir), isDir.boolValue else {
            completeActive(code: "badRequest", message: "directory does not exist: \(directory)")
            return
        }

        let options: [ICDownloadOption: Any] = [
            ICDownloadOption.downloadsDirectoryURL: URL(fileURLWithPath: directory),
            ICDownloadOption.saveAsFilename: fileName,
            ICDownloadOption.overwrite: false,
            ICDownloadOption.deleteAfterSuccessfulDownload: false,
            ICDownloadOption.sidecarFiles: false,
        ]
        // 停滞監視: requestDownloadFile は成功時コールバックしか保証しないため、
        // 転送が止まったまま戻らない経路を watchdog で打ち切る。
        activeStartedAt = Date()
        lastTransferSize = -1
        lastTransferProgressAt = Date()
        startWatchdog()
        state.device.requestDownloadFile(
            cameraFile,
            options: options,
            downloadDelegate: target,
            didDownloadSelector: #selector(DownloadTarget.didDownloadFile(_:error:options:contextInfo:)),
            contextInfo: nil
        )
    }

    func downloadDidFinish(requestId: Any, error: NSError?, options: [String: Any]) {
        guard let current = active, !current.completed else { return }
        // requestId の一致確認 (型が Any なので文字列化して比較)。
        guard String(describing: current.requestId) == String(describing: requestId) else { return }
        if let error = error {
            completeActive(code: "downloadFailed", message: "\(error.localizedDescription) (code \(error.code))")
            return
        }
        guard case .download(let itemId, let directory, let fileName) = current.kind else {
            completeActive(code: "downloadFailed", message: "internal state mismatch")
            return
        }
        // 実際に保存されたファイル名 (ICOverwrite=false で衝突すると別名になり得る)。
        let savedName = (options[ICDownloadOption.savedFilename.rawValue] as? String) ?? fileName
        let savedPath = (directory as NSString).appendingPathComponent(savedName)
        var size: Int64 = -1
        if let attrs = try? FileManager.default.attributesOfItem(atPath: savedPath),
           let fileSize = attrs[.size] as? NSNumber {
            size = fileSize.int64Value
        }
        if size < 0 {
            completeActive(code: "downloadFailed", message: "downloaded file missing at \(savedPath)")
            return
        }
        emit([
            "type": "downloaded",
            "requestId": current.requestId,
            "itemId": itemId,
            "file": savedPath,
            "size": size,
        ])
        markActiveCompleted()
    }

    // MARK: 完了管理

    private func completeActive(code: String, message: String) {
        guard var current = active, !current.completed else { return }
        current.completed = true
        active = current
        emitError(requestId: current.requestId, code: code, message: message)
        finishActive()
    }

    private func markActiveCompleted() {
        guard var current = active else { return }
        current.completed = true
        active = current
        finishActive()
    }

    private func finishActive() {
        watchdogTimer?.invalidate()
        watchdogTimer = nil
        active = nil
        activeDownloadTarget = nil
        pumpQueue()
    }
}

// MARK: - stdin リーダ (別スレッド)

/// stdin を1行ずつ読み、ロック付きキューに積む。EOF で eof フラグを立てる。
final class StdinReader: NSObject {
    private let lock = NSLock()
    private var lines: [String] = []
    private var eofFlag = false

    func start() {
        let thread = Thread(target: self, selector: #selector(run), object: nil)
        thread.name = "stdin-reader"
        thread.start()
    }

    @objc private func run() {
        var buffer = Data()
        let newline = UInt8(ascii: "\n")
        while true {
            let chunk = FileHandle.standardInput.availableData
            if chunk.isEmpty {
                lock.lock()
                eofFlag = true
                if !buffer.isEmpty, let rest = String(data: buffer, encoding: .utf8) {
                    lines.append(rest)
                }
                lock.unlock()
                return
            }
            buffer.append(chunk)
            while let range = buffer.range(of: Data([newline])) {
                let lineData = buffer.subdata(in: 0..<range.lowerBound)
                buffer.removeSubrange(0...range.lowerBound)
                if let line = String(data: lineData, encoding: .utf8) {
                    lock.lock()
                    lines.append(line)
                    lock.unlock()
                }
            }
        }
    }

    func drain() -> (lines: [String], eof: Bool) {
        lock.lock()
        defer { lock.unlock() }
        let out = lines
        lines.removeAll()
        return (out, eofFlag)
    }
}

// MARK: - list-once

/// 診断用: N 秒ブラウズして検出デバイスを deviceAdded 行で出して終了する。
final class ListOnceDelegate: NSObject, ICDeviceBrowserDelegate {
    private let browser = ICDeviceBrowser()
    private var sawDevice = false
    private let timeoutSeconds: TimeInterval

    init(timeoutSeconds: TimeInterval) {
        self.timeoutSeconds = timeoutSeconds
    }

    func start() {
        browser.delegate = self
        // browsedDeviceTypeMask は「カメラ | ローカル」のビットマスク。
        // NS_ENUM インポートのため rawValue 同士を整数で合成する。値は ICDevice.h の
        // 固定公開値 (camera=0x1, local=0x100)。
        // 読み取り専用ポリシーとして USB/FireWire 直結 (local) のみをブラウズし、
        // ネットワーク共有 (shared=0x200) / Bonjour (0x400) / Bluetooth (0x800) は含めない。
        let maskBits: UInt = ICDeviceTypeMask.camera.rawValue |
            ICDeviceLocationTypeMask.local.rawValue
        browser.browsedDeviceTypeMask = ICDeviceTypeMask(rawValue: maskBits) ?? ICDeviceTypeMask.camera
        browser.start()
        emit(["type": "log", "message": "list-once: browsing for \(timeoutSeconds)s"])
    }

    func deviceBrowser(_ browser: ICDeviceBrowser, didAdd device: ICDevice, moreComing: Bool) {
        guard let camera = device as? ICCameraDevice else { return }
        sawDevice = true
        emit([
            "type": "deviceAdded",
            "deviceId": deviceIdentifier(camera),
            "name": camera.name ?? "",
            "serial": camera.serialNumberString ?? NSNull(),
            "persistentId": camera.persistentIDString ?? NSNull(),
            "transport": transportString(camera),
            "usbVendorId": camera.usbVendorID,
            "usbProductId": camera.usbProductID,
        ])
    }

    func deviceBrowser(_ browser: ICDeviceBrowser, didRemove device: ICDevice, moreGoing: Bool) {
        emit(["type": "deviceRemoved", "deviceId": deviceIdentifier(device)])
    }

    func finish() {
        browser.stop()
        emit(["type": "log", "message": "list-once: done (devices seen: \(sawDevice ? "yes" : "no"))"])
        exit(0)
    }
}

// MARK: - エントリポイント

let helperVersion = "1"

func printUsage() {
    fputs("usage: photoorganizer-camera-helper <serve|--version|list-once [--timeout-seconds N]>\n", stderr)
}

// stdout を無バッファ化: 1行書くたびに即座に flush されるようにする。
setvbuf(stdout, nil, _IONBF, 0)

let arguments = Array(CommandLine.arguments.dropFirst())

if arguments.first == "--version" {
    print("photoorganizer-camera-helper \(helperVersion)")
    exit(0)
}

guard let command = arguments.first else {
    printUsage()
    exit(2)
}

switch command {
case "serve":
    let engine = HelperEngine()
    let reader = StdinReader()
    engine.start()
    reader.start()

    // stdin ポーリングタイマ (RunLoop 上で行を処理する)。
    Timer.scheduledTimer(withTimeInterval: 0.05, repeats: true) { timer in
        let drained = reader.drain()
        for line in drained.lines {
            let trimmed = line.trimmingCharacters(in: .whitespaces)
            if !trimmed.isEmpty {
                engine.handleCommandLine(trimmed)
            }
        }
        if drained.eof {
            timer.invalidate()
            engine.notifyStdinEOF()
        }
    }
    RunLoop.current.run()

case "list-once":
    var timeoutSeconds: TimeInterval = 5
    if let index = arguments.firstIndex(of: "--timeout-seconds"),
       index + 1 < arguments.count,
       let value = TimeInterval(arguments[index + 1]), value > 0 {
        timeoutSeconds = value
    }
    let delegate = ListOnceDelegate(timeoutSeconds: timeoutSeconds)
    delegate.start()
    Timer.scheduledTimer(withTimeInterval: timeoutSeconds, repeats: false) { _ in
        delegate.finish()
    }
    RunLoop.current.run()

default:
    printUsage()
    exit(2)
}
