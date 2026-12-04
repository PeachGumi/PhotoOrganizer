#!/usr/bin/env bash
# photoorganizer-camera-helper を swiftc 直コンパイルでビルドする。
# 使い方: build_macos_camera_helper.sh <arm64|x64> <出力ファイル>
set -euo pipefail

if [[ $# -ne 2 ]]; then
  echo "usage: $0 <arm64|x64> <output-file>" >&2
  exit 2
fi

arch="$1"
output="$2"

case "$arch" in
  arm64) target="arm64-apple-macos13.0" ;;
  x64)   target="x86_64-apple-macos13.0" ;;
  *)
    echo "unsupported arch: $arch (expected arm64 or x64)" >&2
    exit 2
    ;;
esac

script_dir="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
repo_root="$(cd "$script_dir/.." && pwd)"
source_file="$repo_root/src/PhotoOrganizer.CameraHelper.macOS/main.swift"

if [[ ! -f "$source_file" ]]; then
  echo "missing helper source: $source_file" >&2
  exit 1
fi

mkdir -p "$(dirname "$output")"

xcrun swiftc -O \
  -target "$target" \
  -warnings-as-errors \
  -framework ImageCaptureCore \
  -o "$output" \
  "$source_file"

chmod +x "$output"
echo "built photoorganizer-camera-helper ($arch): $output"
