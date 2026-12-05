#!/usr/bin/env bash
# ローカルでビルドした PhotoOrganizer を既存の「Photo Organizer.app」へインストールする。
#
# 手順 (README / Scripts/smoke_package_macos.sh のバンドル構造が正本):
#   1. dotnet publish -c Release -r osx-arm64 --self-contained true を一時ディレクトリへ
#   2. 対象 .app の Contents/MacOS を publish 出力で rsync --delete 差替え
#      (Info.plist と Contents/Resources は既存のものをそのまま保持する)
#   3. Info.plist の PhotoOrganizerSourceCommit を現在の git short hash で更新
#   4. Contents/MacOS 内の PhotoOrganizer 本体以外の全ファイルをアドホック署名
#   5. 本体 PhotoOrganizer と .app を entitlements 付きでアドホック署名
#      ※ --options runtime (hardened runtime) は付けない。付けるとアドホック署名の
#        libhostfxr.dylib が Team ID 不一致で読めず起動不能になった実例がある
#   6. codesign --verify --deep --strict で検証
#   7. 起動スモーク:
#      - 既定 (/Applications/Photo Organizer.app) のとき:
#        open -a で通常起動し、本体と photoorganizer-camera-helper serve の
#        両プロセスが生存していることを pgrep で確認する (終了させない)
#      - それ以外 (--app 指定) のとき:
#        本体バイナリを直接起動し、libhostfxr ロード失敗などで即死しないこと
#        (数秒生存 + helper プロセスが立つこと) を確認したうえで終了させる
#
# インストール対象は既定で /Applications/Photo Organizer.app。バックアップは取らない。
#
# 使い方:
#   Scripts/install_local_macos.sh [--app <path>] [--skip-smoke]
set -euo pipefail

repo_root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$repo_root"

DOTNET="${DOTNET:-$HOME/.dotnet/dotnet}"
export DOTNET_CLI_TELEMETRY_OPTOUT=1

app_path="/Applications/Photo Organizer.app"
skip_smoke=0

usage() {
  cat >&2 <<'EOF'
usage: Scripts/install_local_macos.sh [--app <path>] [--skip-smoke]
EOF
  exit 2
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --app)
      [[ $# -ge 2 ]] || usage
      app_path="$2"
      shift 2
      ;;
    --skip-smoke)
      skip_smoke=1
      shift
      ;;
    *) usage ;;
  esac
done

fail() {
  echo "install_local_macos: $1" >&2
  exit 1
}

[[ -d "$app_path" ]] || fail "対象アプリが存在しない: $app_path (先に一度 DMG 版等を導入すること)"
[[ -x "$DOTNET" ]] || fail "dotnet が見つからない: $DOTNET"

# 必ず正規のバンドルだけを対象にする
[[ -f "$app_path/Contents/Info.plist" ]] || fail "Info.plist がない正規バンドルではない: $app_path"
bundle_id="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleIdentifier' "$app_path/Contents/Info.plist" 2>/dev/null || true)"
[[ "$bundle_id" == "com.peachgumi.photoorganizer" ]] || \
  fail "CFBundleIdentifier が com.peachgumi.photoorganizer ではない ($bundle_id): 対象誤認防止のため中止"
[[ -d "$app_path/Contents/MacOS" ]] || fail "Contents/MacOS がない: $app_path"

# working tree が dirty なら、何が入るのか確定できないので中止する
if [[ -n "$(git status --porcelain)" ]]; then
  git status --short >&2
  fail "working tree が dirty。コミット済みの状態から入れること"
fi

default_app="/Applications/Photo Organizer.app"
is_default=0
if [[ "$app_path" == "$default_app" ]]; then
  is_default=1
fi

# 既定の導入先に実行中インスタンスがあるなら、置換前に丁寧に終了させる。
# 取り込み中はアプリが終了を拒否する。その場合はユーザーデータの一貫性を優先して中止する。
# --app 指定 (既定以外) の場合は対象を直接起動・終了するスモークなので、
# 実行中の本番アプリには一切触れない。
quit_running_instance() {
  osascript -e 'tell application id "com.peachgumi.photoorganizer" to quit' >/dev/null 2>&1 || true
  local waited=0
  while pgrep -f "$app_path/Contents/MacOS/PhotoOrganizer" >/dev/null 2>&1; do
    if [[ "$waited" -ge 20 ]]; then
      return 1
    fi
    sleep 1
    waited=$((waited + 1))
  done
  return 0
}

if [[ "$is_default" -eq 1 ]]; then
  if pgrep -f "$app_path/Contents/MacOS/PhotoOrganizer" >/dev/null 2>&1; then
    echo "実行中の Photo Organizer を終了させています (取り込み中は拒否されます)..."
    if ! quit_running_instance; then
      fail "実行中インスタンスが終了しない (取り込み中など)。中止します"
    fi
    echo "終了を確認しました"
  fi
fi

entitlements="packaging/macos/PhotoOrganizer.entitlements"
[[ -f "$entitlements" ]] || fail "entitlements がない: $entitlements"

publish_dir="$(mktemp -d "${TMPDIR:-/tmp}/photoorganizer-publish.XXXXXX")"
cleanup() {
  rm -rf "$publish_dir"
}
trap cleanup EXIT

echo "==> dotnet publish (osx-arm64) を実行しています..."
"$DOTNET" publish src/PhotoOrganizer.App/PhotoOrganizer.App.csproj \
  -c Release -r osx-arm64 --self-contained true \
  -o "$publish_dir" | tail -3

for required in PhotoOrganizer PhotoOrganizer.dll PhotoOrganizer.runtimeconfig.json photoorganizer-camera-helper libhostfxr.dylib; do
  [[ -s "$publish_dir/$required" ]] || fail "publish 出力に $required がない"
done

echo "==> Contents/MacOS を差替えています (Info.plist と Contents/Resources は保持)..."
rsync -a --delete "$publish_dir/" "$app_path/Contents/MacOS/"
chmod +x "$app_path/Contents/MacOS/PhotoOrganizer" "$app_path/Contents/MacOS/photoorganizer-camera-helper" 2>/dev/null || true

commit_hash="$(git rev-parse --short HEAD)"
echo "==> Info.plist の PhotoOrganizerSourceCommit を $commit_hash に更新..."
plist="$app_path/Contents/Info.plist"
if /usr/libexec/PlistBuddy -c 'Print :PhotoOrganizerSourceCommit' "$plist" >/dev/null 2>&1; then
  /usr/libexec/PlistBuddy -c "Set :PhotoOrganizerSourceCommit $commit_hash" "$plist"
else
  /usr/libexec/PlistBuddy -c "Add :PhotoOrganizerSourceCommit string $commit_hash" "$plist"
fi
plutil -lint "$plist" >/dev/null

echo "==> アドホック署名を更新しています (hardened runtime は付けない)..."
main_executable="$app_path/Contents/MacOS/PhotoOrganizer"
# 本体以外の全ファイルを先に署名する。非 Mach-O (.json/.dll) には xattr 署名、
# Mach-O (dylib / camera-helper) には embedded 署名が付く。本体より先にやらないと
# .app 全体署名のシール対象のハッシュと食い違う。
while IFS= read -r -d '' file; do
  [[ "$file" == "$main_executable" ]] && continue
  codesign --force --sign - "$file" >/dev/null 2>&1 || \
    echo "  注意: 署名できなかった (非対象の可能性): $file" >&2
done < <(find "$app_path/Contents/MacOS" -type f -print0)

# 本体と .app には entitlements (allow-jit) を付ける。
# --options runtime はアドホック署名と併用すると libhostfxr.dylib を読めず起動不能になるため絶対に付けない。
codesign --force --sign - --entitlements "$entitlements" "$main_executable"
codesign --force --sign - --entitlements "$entitlements" "$app_path"

echo "==> 署名を検証しています..."
codesign --verify --deep --strict --verbose=1 "$app_path" 2>&1 | sed 's/^/  /'

# アドホック署名に hardened runtime フラグが残っていたら起動不能なのでここで止める
flags="$(codesign -dv "$app_path" 2>&1 | grep '^CodeDirectory' | grep -o 'flags=0x[0-9a-f]*([^)]*)' || true)"
if [[ "$flags" == *runtime* ]]; then
  fail "hardened runtime フラグが付いています ($flags)。アドホック署名では起動不能になるため中止"
fi

smoke_direct_binary() {
  # 既定以外のインストール先: 本体バイナリを直接起動し、dyld ロード失敗などで
  # 即死しないことと helper が立つことを確認してから終了させる。
  echo "==> 起動スモーク: 本体バイナリを直接起動します..."
  "$main_executable" >/dev/null 2>&1 &
  local main_pid=$!
  local ok=1
  sleep 5
  if ! kill -0 "$main_pid" 2>/dev/null; then
    echo "  失敗: 本体プロセスが 5 秒以内に終了した (libhostfxr ロード失敗などの可能性)" >&2
    ok=0
  elif ! pgrep -f "$app_path/Contents/MacOS/photoorganizer-camera-helper serve" >/dev/null 2>&1; then
    echo "  失敗: photoorganizer-camera-helper serve プロセスが見つからない" >&2
    ok=0
  fi
  # スモークで立てたインスタンスは必ず畳む (既定アプリの実行中インスタンスではない)
  kill "$main_pid" 2>/dev/null || true
  local waited=0
  while kill -0 "$main_pid" 2>/dev/null; do
    [[ "$waited" -ge 10 ]] && { kill -9 "$main_pid" 2>/dev/null || true; break; }
    sleep 1
    waited=$((waited + 1))
  done
  pkill -f "$app_path/Contents/MacOS/photoorganizer-camera-helper serve" 2>/dev/null || true
  [[ "$ok" -eq 1 ]] || fail "起動スモークに失敗"
  echo "  起動スモーク OK (本体 + camera-helper の生存を確認)"
}

if [[ "$skip_smoke" -eq 0 ]]; then
  if [[ "$is_default" -eq 1 ]]; then
    echo "==> 起動スモーク: open -a で通常起動します..."
    open -a "$app_path"
    sleep 5
    pgrep -f "$app_path/Contents/MacOS/PhotoOrganizer" >/dev/null 2>&1 || \
      fail "起動後に本体プロセスが見つからない"
    pgrep -f "$app_path/Contents/MacOS/photoorganizer-camera-helper serve" >/dev/null 2>&1 || \
      fail "起動後に photoorganizer-camera-helper serve プロセスが見つからない"
    echo "  起動スモーク OK (実行中のまま残します)"
  else
    smoke_direct_binary
  fi
fi

echo "インストール完了: $app_path (commit $commit_hash)"
