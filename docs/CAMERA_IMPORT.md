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
   │     ~/Library/Application Support/PhotoOrganizer/CameraStaging/device-<deviceKeyのSHA-256先頭16hex>/<カメラ内相対パス>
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
- 処理中に切断・失敗・キャンセルが起きると取り込みは失敗として中断され (画面の詳細行に理由を表示)、
  確定済みのステージングファイルは残ります (次回再利用される)。台帳には記録しません。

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
{"type":"log","message":"..."}   // 診断用。App は Trace 診断出力に流すだけで UI のログ欄には出さない
```

- `path` は parentFolder をたどったカメラ内フォルダ階層 + ファイル名 ("/" 区切り、先頭スラッシュなし)。
- 日付は ISO8601 (UTC)。カメラが日付を返さない場合は null。
- カタログ取得は openSession → deviceDidBecomeReady(withCompleteContentCatalog:) を最大90秒待つ
  (超過は code=timeout)。既に完全カタログの準備が済んでいるセッションでは待たず、
  その時点のコンテンツツリーを走査して返す (カタログ応答ごとに itemId の対応表は更新される)。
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

- 転送途中の切断・失敗・キャンセル: `.camera-partial-*` は残り、次回の取り込み開始時
  (`PrepareDeviceRoot`) に削除されます。確定済みのステージングファイルは残り、
  次回取り込みで再利用されます (同パス・同サイズなら再転送しない)。
- 失敗・キャンセル後に自動で再取り込みする仕組みはありません。
  カメラの再接続 (自動取り込み ON の場合) または手動ボタンで再実行します。
- 台帳が無い/壊れた場合: USB 転送は増えるが、保存先側の SHA-256 照合で重複取り込みは防止されます。
- ヘルパーが異常終了した場合: App 側が指数バックオフ (1秒から倍々、上限60秒) で再起動します。
  再起動に伴い全カメラは一度切断扱いになり、ヘルパーが報告し直した時点で接続イベントが再度発生します
  (自動取り込み ON なら取り込みもやり直されます)。
- カメラ側の台帳記録は最終検証 (SafeToReuse) 通過時のみ。失敗時は次回再試行対象のままです。

## App 側の UI 挙動

本節は実装 (`MainWindowViewModel.CameraWorkflow.cs` / `CameraDeviceService.cs`) に照合済みです。

### 画面と設定

- メイン画面の「カメラ (USB接続)」欄に、状態行 (CameraStatusText) と詳細行 (CameraDetailText)、
  「カメラから取り込む」ボタン。この欄自体は macOS かつヘルパーが存在する環境でだけ表示されます。
  ボタンが押せるのは「カメラ接続中・処理中でない・保存先が入力済み」のときだけです。
- 設定画面の「カメラ直接取り込み」セクション:
  - チェックボックス **「カメラ接続時に自動で取り込む」** (`CameraAutoImport`、既定 ON)
  - テキストボックス **「カメラ取り込みのイベント名」** (`CameraEventName`、既定「カメラ取り込み」。
    空欄なら既定値にフォールバック)
  - 変更は即座に settings.json へ保存されます。

### 自動取り込みのトリガーと待機

- 自動取り込みのトリガーは**カメラの接続イベント**です。接続時点で自動取り込み ON なら待機列に入ります。
- 他の取り込み/スキャン実行中に接続された場合は待機列に残り、アイドルに戻った時点で順次開始されます。
  複数台が接続された場合も接続順に1台ずつ処理されます。
- 保存先が未設定/存在しない、またはイベント名がフォルダ名として使えない場合、
  自動取り込みは保留され (ログに理由を出力)、その接続では自動では実行されません。
  設定を直してもその場では再開されないので、再接続するか手動で実行してください。
- 失敗・キャンセル後に自動で再試行する仕組みはありません。
  カメラの再接続 (自動取り込み ON の場合) または「カメラから取り込む」で再実行します。
- 自動取り込みを後から ON にしても、**すでに接続済みのカメラでは自動では始まりません**
  (接続イベントがトリガーなので)。手動ボタンを使うか再接続してください。

### イベント名の決まり方

- **手動**: メイン画面の「イベント名」が入力済みならそれが優先。未入力なら設定の
  「カメラ取り込みのイベント名」が使われます。
- **自動**: 常に設定の「カメラ取り込みのイベント名」です (空欄なら既定「カメラ取り込み」)。
- イベント名はフォルダ名に使えない文字 (`/` `\` `:` 等) を `_` に置き換えて利用します
  (既存の SDカード経路と同じサニタイズ)。

### 取り込みの流れ

1. カタログ取得 → 台帳 (`camera-import-ledger.json`) 照合と対応拡張子でフィルタし、
   撮影日時順に並べて **8 GiB ごとのバッチ**に分割する計画を立てます
   (上限を超える単一ファイルは単独で1バッチ)。
   - 対象は JPG/JPEG・MOV/MP4・設定済み RAW 拡張子 (既定に `.dng` を含む)。
     サイズ 0 以下の項目は警告付きで除外されます。
2. **バッチごとに**、独立した1回の取り込みとして次を実行します。
   - 転往前にステージング領域の空き容量を確認: 「バッチの残り転送バイト数 + 1 GiB の余裕」以上を要求。
     空き容量を測定できない場合も失敗として扱います (安全側)。
   - 1ファイルずつ直列に USB 転送 (`.camera-partial-*` 名でデバイス用ルート直下に受ける) →
     実サイズとカタログの size、ヘルパー報告の size を照合 → 一致すれば確定名へ非上書きリネーム。
   - **転送タイムアウトはファイルごと**に `size ÷ 1 MiB/s × 3 + 30秒` で決め、
     **下限1分・上限30分**にクランプします (実効上限 30分)。
   - バッチ分が揃ったら `ScanStagedCameraFolder` → 既存の `ImportAsync` で保存先へコピー。
     保存先フォルダ構成は既存と同じ `yyyy/yyyy-MM-dd_イベント名/{JPG,RAW,MP4}` で、
     日付は**バッチ内で最も早い撮影日**が使われます。バッチ内で複数の撮影日が混ざる場合や、
     バッチをまたぐ場合は、ひとつのイベントが日付違いの複数フォルダに分かれることがあります。
   - コピー後にステージングを再スキャンし、全対象ファイルが保存先で SHA-256 照合・
     書き込み完了まで検証されます (既存経路どおり)。
   - **最終検証 (SafeToReuse) を通過したバッチだけ**台帳にキーを記録し、
     検証済みファイルをステージングから削除します (空フォルダは残ります)。
   - 台帳の保存に失敗しても警告ログだけで取り込みは完了扱いです
     (保存先の SHA-256 照合で重複は防がれますが、次回の USB 転送は増えます)。
3. 進捗表示: 転送中は「カメラから転送中 n/N」(N は未転送分の件数。ステージング再利用分は含まない)、
   コピー/検証中は既存の取り込み進捗表示がそのまま使われます。

### 状態表示とキャンセル

- 状態行 (CameraStatusText) は接続状態のみ: 「カメラ: 未対応」「カメラ: 未接続」
  「カメラ: 接続中 <名前>」(複数台は読点つなぎ)。
- 詳細行 (CameraDetailText) は、進行中は「<名前> から取り込んでいます」、完了後は
  「前回の取り込み: コピー X / 既存一致 Y / 失敗 Z、保存先 <最後のバッチのパス>」、
  失敗・キャンセル時はその理由メッセージ。**カメラを抜いても直前の結果/失敗理由は残ります**。
- キャンセルは処理中に表示される既存の「キャンセル」ボタンです。転送/コピーを中断し、
  中断されたバッチは台帳に記録されず、確定済みのステージングファイルは残ります。
- 取り込み中にカメラが切断されると、App 側からもキャンセルをかけて中断します
  (詳細行: 「カメラが切断されました。転送済みのファイルは次回再利用します。」)。
- 複数台接続時に**手動**取り込みで対象になるのは接続中リストの先頭の1台です (台選択の UI はありません)。

### 失敗・切断時の挙動と再利用

- 失敗・キャンセル・切断が起きたバッチは台帳に記録されません。確定済み (サイズ照合済み) の
  ステージングファイルは残り、次回実行時に同じパス・同じサイズなら再転送せず再利用されます。
  `.camera-partial-*` の中途ファイルは次回の取り込み開始時に削除され、そのファイルは転送し直します。
- 台帳のキーは「デバイスキー (シリアル優先、次いで persistentId、無ければ名前) +
  カメラ内相対パス + サイズ + 作成/更新日時(秒)」です。
  ライブラリからファイルを削除しても、台帳にキーが残っている限り再取り込み (再転送) は行われません。
  台帳ファイル `camera-import-ledger.json`
  (`~/Library/Application Support/PhotoOrganizer/` 配下) を削除すると次回は全件が転送対象に戻りますが、
  保存先のサイズ + SHA-256 照合で重複コピーは防がれます。
- 初回接続時 (台帳未記録) はカメラ内の全対象ファイルが転送対象です。
  既に SDカード経由で取り込み済みのファイルも、保存先ライブラリとのサイズ + SHA-256 照合で
  「既存一致」となりコピーはスキップされますが、**USB 転送自体は行われるため転送時間はかかります**。

### その他の実装上の扱い

- マスストレージ (transport=massStorage) のデバイスはヘルパーが報告しても App 側で無視します。
  テスト用に `PHOTOORGANIZER_CAMERA_ALLOW_MASS_STORAGE=1` を設定して起動した場合だけ受け付けます
  (環境変数はアプリ起動時に読まれます)。
- ステージングは内蔵ストレージ上にあるため、カメラ取り込みでは「保存先は取り込み元と
  別ボリューム/別物理デバイス」のチェックは適用されません (SDカード経路と異なり、
  同一内蔵ディスクへのコピーで停止しません)。
- ヘルパーが異常終了した場合、App 側が指数バックオフ (1秒から倍々、上限60秒) で再起動します。
  再起動のたびに全カメラが一度切断扱いになり、ヘルパーが報告し直した時点で改めて接続イベントが
  発生します (自動取り込み ON なら未転送分からやり直されます)。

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
- [ ] GR IV で 4GB を超える動画ファイルが転送できるか
      (GR III は Mac から 4GB 以上のファイルを転送できないと公式に案内されている。
      GR IV で同様の制限が無いか、制限がある場合どういう失敗になるかを確認)
- [ ] 色空間を AdobeRGB に設定したときの `_R0000001.JPG` (先頭がアンダースコア) が
      カタログに現れ、正しく取り込めるか
- [ ] 再生ボタン長押しで内蔵メモリとSDの表示を切り替えたあと、次回のカタログが
      切り替え後のストレージの内容を返すか (カメラの再接続やセッションの張り直しが要るか)

## 開発者向けメモ

- ヘルパーのソースは `src/PhotoOrganizer.CameraHelper.macOS/main.swift` (SwiftPM/Xcode プロジェクトは無し)。
  `Scripts/build_macos_camera_helper.sh <arm64|x64> <出力>` が swiftc 直コンパイル
  (`-target {arm64|x86_64}-apple-macos13.0`) する。
- dotnet ビルド/publish 時、**ビルドホストが macOS のときだけ** App の csproj の MSBuild ターゲットが
  ヘルパーをコンパイルし、`$(OutDir)` と publish 出力に `photoorganizer-camera-helper` として同梱する
  (RID osx-arm64→arm64、osx-x64→x64、RID無し→ホストarch)。Windows/Linux ホストでは何もしない。
- リリースワークフローではアプリバンドル内の全 Mach-O が署名されるループにヘルパーも乗る。
  加えて `Contents/MacOS/photoorganizer-camera-helper` の存在と Mach-O であることを検査する。
