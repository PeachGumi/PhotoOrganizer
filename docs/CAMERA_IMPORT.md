# カメラ直接取り込み (macOS / PTP・MTP)

Photo Organizer は SDカード経路に加えて、**USBケーブルで直接接続したカメラ**からの取り込みに対応します
(現在は macOS のみ)。対象は RICOH GR IV のように、USB接続するとマスストレージではなく
**PTP/MTP デバイスとしてだけ見える**カメラです。

## 対応条件

| 条件 | 内容 |
|---|---|
| OS | macOS 13 以降 (Windows / Linux は対象外。カメラ機能は無効で既存機能は不変) |
| 接続方式 | PTP/MTP で見えるカメラ (例: RICOH GR IV は USB-C で MTP のみ対応) |
| ストレージ | カメラ内で見えているストレージは一度に片方。GR IV は SD挿入時は SD内、未挿入時は内蔵メモリが見える |
| 対象外 | USBマスストレージ (MSC) でマウントされるカメラやカードリーダーは **既存の SDカード経路** を使う。ヘルパーは mass storage のデバイスも報告するが App 側は無視する (テスト用に `PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE=1` のときだけ受け付ける) |

## 仕組み

```
カメラ (PTP/MTP)
   │  ImageCaptureCore (ICDeviceBrowser / ICCameraDevice)
   ▼
photoorganizer-camera-helper  … アプリバンドル Contents/MacOS に同梱される Swift 製の小さな常駐プロセス
   │  stdin/stdout の JSON Lines (後述)
   ▼
PhotoOrganizer (.NET)
   │  1. カタログ取得 → 取り込み計画 (対応拡張子のみ・台帳照合)
   │  2. バッチごとに USB 転送 → ローカルステージング
   │     ~/Library/Application Support/PhotoOrganizer/CameraStaging/<deviceKey>/<カメラ内相対パス>
   │     (転送中は .camera-partial-* 名、サイズ照合後に確定名へ非上書きリネーム)
   ▼
既存 ImportCoordinator (保存先の SHA-256 重複照合・日付フォルダ・_2 連番の非上書きコピー・永続化・最終検証)
   │
   ▼
取り込み済み台帳 camera-import-ledger.json に記録 (次回の USB 再転送を避ける)
```

- ヘルパーは「デバイス検知・カタログ取得・1ファイルのダウンロード」だけを行う薄い層です。
- 取り込み済み判定は台帳 (最終検証 SafeToReuse に到達したバッチのアイテムだけ記録) ですが、
  台帳が無くても保存先側の SHA-256 照合でライブラリ重複は生じません (余分な USB 転送が起きるだけ)。
- 処理中に切断・失敗・キャンセルが起きると Blocked 表示になり、ステージング済みファイルは残ります
  (次回再利用される)。台帳には記録しません。

## プロトコル仕様 (ヘルパー ↔ App)

JSON Lines (UTF-8、1行1オブジェクト)。起動は `photoorganizer-camera-helper serve`。
stdin が閉じたらセッションを閉じて終了する。`--version` で版表示して終了。
`list-once [--timeout-seconds N]` で N 秒ブラウズした結果を deviceAdded 行で出して終了する診断用。

### stdout (ヘルパー → App)

```jsonc
{"type":"ready","version":"1"}
{"type":"deviceAdded","deviceId":"<helper内一意文字列>","name":"RICOH GR IV",
 "serial":"<serialNumberString or null>","persistentId":"<persistentIDString or null>",
 "transport":"usb|massStorage|network|other","usbVendorId":1234,"usbProductId":5678}
{"type":"deviceRemoved","deviceId":"..."}
{"type":"catalog","requestId":1,"deviceId":"...","items":[
  {"itemId":"<helper内一意>","path":"DCIM/100RICOH/R0000001.JPG","name":"R0000001.JPG",
   "size":123,"created":"2026-12-05T10:00:00Z","modified":"2026-12-05T10:00:00Z",
   "storageHint":"<トップフォルダ名 or null>"}]}
{"type":"downloaded","requestId":2,"itemId":"...","file":"/abs/path/.camera-partial-xxxx","size":123}
{"type":"error","requestId":2,"code":"deviceGone|timeout|downloadFailed|notFound|badRequest|sessionFailed","message":"..."}
{"type":"log","message":"..."}   // 診断用。App はログ欄に出さなくてよい
```

- `path` は parentFolder をたどったカメラ内フォルダ階層 + ファイル名 ("/" 区切り、先頭スラッシュなし)。
- 日付は ISO8601 (UTC)。カメラが日付を返さない場合は null。
- カタログ取得は openSession → deviceDidBecomeReady(withCompleteContentCatalog:) を最大90秒待つ
  (超過は code=timeout)。既に完全カタログ済みなら直近のスナップショットを返す。
- deviceId は device.uuidString 優先。serial/persistentId は取れる場合だけ入る。
- transport は ICDevice.transportType を usb / massStorage / network / other に写像。
- ダウンロードで保存された実ファイル名が指定と違う場合 (ICOverwrite=false の衝突回避)、
  実際に保存された方のパスを file に入れる。size は完了後に実ファイルを stat した値。

### stdin (App → ヘルパー)

```jsonc
{"cmd":"catalog","requestId":1,"deviceId":"..."}
{"cmd":"download","requestId":2,"deviceId":"...","itemId":"...",
 "directory":"/abs/dir","fileName":".camera-partial-<guid>"}
```

- ダウンロードは ICDownloadsDirectoryURL=directory, ICSaveAsFilename=fileName,
  ICOverwrite=false, ICDeleteAfterSuccessfulDownload=false, ICDownloadSidecarFiles=false で要求する。
- 1リクエストにつき必ず1つの応答 (catalog / downloaded / error) を返す。
- JSON が壊れている等で requestId を読めない場合は requestId を null にした error を返す。
- デバイスが切断されると、未完了・待機中のリクエストは code=deviceGone で失敗する。
- リクエストはヘルパー内で直列に処理される (同一セッションでの同時転送を避けるため)。

### error コード一覧

| code | 意味 |
|---|---|
| deviceGone | リクエスト中/前にデバイスが切断された |
| timeout | 完全カタログが90秒以内に得られなかった |
| downloadFailed | ダウンロード要求の失敗、または保存ファイルの stat 失敗 |
| notFound | 未知の deviceId / itemId |
| badRequest | JSON 不正、必須フィールド欠落、directory が非絶対パス、fileName 不正など |
| sessionFailed | セッションを開けない / セッションが閉じた / 未オープン |
| notAuthorized | (予約) コンテンツアクセス拒否。macOS では発生しない想定 (後述) |

## 安全性

- **カメラ上のファイルを削除・変更する API は一切呼ばない**
  (requestDeleteFiles / deleteFiles / ICDeleteAfterSuccessfulDownload は不使用)。
  プロトコルにも削除系コマンドは存在しません。
- ダウンロードは ICOverwrite=false。既存ファイルを上書きしません。
- ステージングは `.camera-partial-*` の一時名で受け、**カメラ側カタログの size と
  実ファイルサイズを照合してから**確定名へ非上書きリネームします。
- **正直な限界**: PTP/MTP 経由ではカメラ側のコンテンツハッシュを取得する手段が無く、
  カメラ→ステージング間の検証はサイズ照合のみです。ビット化けを検知するものではありません。
  その代わり、ステージング→保存先の間は既存経路どおり SHA-256 で内容照合されます。
- macOS の ICDeviceBrowser の contents/control authorization API は **iOS 専用で
  macOS では利用できません**。したがってヘルパーが明示的に許可要求を出すことはなく、
  notAuthorized は macOS 実機では基本的に発生しません (契約上コードは予約済み)。

## 復旧動作

- 転送途中の切断・失敗・キャンセル: `.camera-partial-*` は残り、起動時/取り込み前に掃除されます。
  確定済みのステージングファイルは残り、次回取り込みで再利用されます (同パス・同サイズなら再転送しない)。
- 台帳が無い/壊れた場合: USB 転送は増えるが、保存先側の SHA-256 照合で重複取り込みは防止されます。
- ヘルパーが異常終了した場合: App 側が指数バックオフ (上限あり) で再起動します。
- カメラ側の台帳記録は最終検証 (SafeToReuse) 通過時のみ。失敗時は次回再試行対象のままです。

## App 側の UI 挙動 (仕様)

> ※ 本節は設計メモの「App」節に基づく仕様記述です。未実装部分は実装後に照合されます。

- メイン画面にカメラ状態行と「カメラから取り込む」ボタン。
- カメラ接続時、自動取り込み ON (既定) かつアイドルなら自動で取り込み開始。処理中なら待機キューへ。
- 設定画面に「カメラ自動取り込み」(CameraAutoImport、既定 true) と
  「イベント名」(CameraEventName、既定 "カメラ取り込み")。
- 取り込みの流れ: カタログ → 計画 → バッチごとに転送 (進捗 n/N, bytes) → サイズ検証 →
  partial を最終名へ no-overwrite move → ScanStagedCameraFolder → ImportAsync →
  SafeToReuse なら台帳記録 + staged 削除。
- 切断/失敗/キャンセル時は Blocked 表示、staged は残す、台帳は記録しない。

## 実機でしか確認できない項目のチェックリスト

次の項目はカメラ実機 (RICOH GR IV 等) が無いと確認できません。`Scripts/camera_helper_probe.py`
(読み取り専用、カメラ内削除は行わない) を使って確認してください。

```bash
# 1. カメラを USB 接続して電源ON (接続モードは PTP/MTP)
# 2. まずヘルパー単体の診断出力でデバイス検出を確認
/path/to/photoorganizer-camera-helper list-once --timeout-seconds 10

# 3. プローブでカタログ表示
python3 Scripts/camera_helper_probe.py --helper /path/to/photoorganizer-camera-helper

# 4. 先頭3件をダウンロードしてサイズ照合
python3 Scripts/camera_helper_probe.py --helper /path/to/photoorganizer-camera-helper \
    --download 3 --out /tmp/camera-probe-out
```

確認項目:

- [ ] deviceAdded の name / serial / transport=usb / usbVendorId / usbProductId が期待どおり出るか
- [ ] catalog の path が `DCIM/100RICOH/...` 形式で、size / created / modified が妥当か
- [ ] SD挿入時と未挿入時で見えるストレージが切り替わること (同時には片方だけ)
- [ ] ダウンロードしたファイルが macOS 上で開けて破損していないか (DNG/JPEG を実際に表示)
- [ ] catalog の size と実ファイルサイズが一致するか (probe が自動照合)
- [ ] **Photos / イメージキャプチャが接続時に自動起動してデバイスを掴んでいないか**。
      掴まれていると sessionFailed や timeout になる。その場合はそれらのアプリを終了するか、
      イメージキャプチャの「このデバイスを接続したとき」設定で自動起動を解除する
- [ ] TCC の許可ダイアログが出るかどうか (macOS では ICC の authorization API が使えないため、
      出るとすれば macOS 側の他の保護層。初回実行時に要観察)
- [ ] 転送中に USB ケーブルを抜いたとき deviceRemoved → 未完了リクエストが deviceGone で返るか
- [ ] 大量ファイル (数千枚) での catalog 所要時間と 90秒タイムアウトの妥当性
- [ ] 内蔵メモリ (SD未挿入) でも同様に列挙・転送できるか

## 開発者向けメモ

- ヘルパーのソースは `src/PhotoOrganizer.CameraHelper.macOS/main.swift` (SwiftPM/Xcode プロジェクトは無し)。
  `Scripts/build_macos_camera_helper.sh <arm64|x64> <出力>` が swiftc 直コンパイル
  (`-target {arm64|x86_64}-apple-macos13.0`) する。
- dotnet ビルド/publish 時、**ビルドホストが macOS のときだけ** App の csproj の MSBuild ターゲットが
  ヘルパーをコンパイルし、`$(OutDir)` と publish 出力に `photoorganizer-camera-helper` として同梱する
  (RID osx-arm64→arm64、osx-x64→x64、RID無し→ホストarch)。Windows/Linux ホストでは何もしない。
- リリースワークフローではアプリバンドル内の全 Mach-O が署名されるループにヘルパーも乗る。
  加えて `Contents/MacOS/photoorganizer-camera-helper` の存在と Mach-O であることを検査する。
