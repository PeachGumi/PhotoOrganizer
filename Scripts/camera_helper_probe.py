#!/usr/bin/env python3
"""photoorganizer-camera-helper の実機確認用プローブ (読み取り専用)。

(システム python3 で動くよう typing.Optional を使い、新しい型注釈構文は避ける)

カメラを USB 接続した状態で実行し、最初に検出されたデバイスのカタログを表示する。
--download N --out DIR を付けると先頭 N 件を指定ディレクトリへダウンロードし、
ヘルパーが報告したサイズと実ファイルサイズを照合する。

このスクリプト自体はカメラ上のファイルを一切削除・変更しない
(ヘルパーのプロトコルにも削除系コマンドは存在しない)。

使い方:
  python3 Scripts/camera_helper_probe.py [--helper PATH] [--timeout-seconds N]
  python3 Scripts/camera_helper_probe.py --download 3 --out /tmp/camera-probe

注意: Photos / イメージキャプチャがデバイス接続時に自動起動して掴んでいると、
セッションを開けない (または catalog が timeout になる) 場合がある。その場合は
それらのアプリを終了してからやり直すこと。
"""

import argparse
import json
import os
import subprocess
import sys
import threading
import time
from typing import Optional

DEFAULT_HELPER_NAMES = [
    "photoorganizer-camera-helper",
]


def find_helper(explicit: Optional[str]) -> str:
    if explicit:
        return explicit
    # 1) PATH、2) 直近の dotnet ビルド出力、の順で探す
    from shutil import which

    for name in DEFAULT_HELPER_NAMES:
        found = which(name)
        if found:
            return found
    repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    candidates = []
    app_bin = os.path.join(repo_root, "src", "PhotoOrganizer.App", "bin")
    for root, _dirs, files in os.walk(app_bin) if os.path.isdir(app_bin) else []:
        for f in files:
            if f in DEFAULT_HELPER_NAMES:
                candidates.append(os.path.join(root, f))
    if candidates:
        candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return candidates[0]
    sys.exit("helper not found: build the app or pass --helper PATH")


class HelperSession:
    def __init__(self, path: str):
        self.proc = subprocess.Popen(
            [path, "serve"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            bufsize=1,
        )
        self.lock = threading.Lock()
        self.events: list[dict] = []
        self.responses: dict[int, dict] = {}
        self.reader = threading.Thread(target=self._read_loop, daemon=True)
        self.reader.start()

    def _read_loop(self):
        assert self.proc.stdout is not None
        for line in self.proc.stdout:
            line = line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError:
                print(f"[probe] unparsable helper output: {line!r}", file=sys.stderr)
                continue
            with self.lock:
                self.events.append(msg)
                rid = msg.get("requestId")
                if isinstance(rid, int) and msg.get("type") in ("catalog", "downloaded", "error"):
                    self.responses[rid] = msg

    def send(self, obj: dict):
        assert self.proc.stdin is not None
        self.proc.stdin.write(json.dumps(obj) + "\n")
        self.proc.stdin.flush()

    def wait_for(self, predicate, timeout: float, description: str):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            with self.lock:
                for event in self.events:
                    if predicate(event):
                        return event
            if self.proc.poll() is not None:
                sys.exit(f"helper exited unexpectedly while waiting for {description}")
            time.sleep(0.05)
        sys.exit(f"timeout waiting for {description}")

    def wait_response(self, request_id: int, timeout: float):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            with self.lock:
                if request_id in self.responses:
                    return self.responses[request_id]
            if self.proc.poll() is not None:
                sys.exit("helper exited unexpectedly while waiting for response")
            time.sleep(0.05)
        sys.exit(f"timeout waiting for response to requestId={request_id}")

    def close(self):
        try:
            if self.proc.stdin:
                self.proc.stdin.close()
        except BrokenPipeError:
            pass
        try:
            self.proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            self.proc.kill()
            self.proc.wait(timeout=5)


def main() -> int:
    parser = argparse.ArgumentParser(description="camera helper probe (read-only)")
    parser.add_argument("--helper", help="path to photoorganizer-camera-helper")
    parser.add_argument("--timeout-seconds", type=float, default=15,
                        help="device discovery wait (default 15)")
    parser.add_argument("--download", type=int, default=0, metavar="N",
                        help="download first N catalog items")
    parser.add_argument("--out", metavar="DIR", help="output directory for --download")
    args = parser.parse_args()

    if args.download > 0 and not args.out:
        parser.error("--download requires --out DIR")

    helper = find_helper(args.helper)
    print(f"[probe] helper: {helper}")

    version = subprocess.run([helper, "--version"], capture_output=True, text=True)
    print(f"[probe] version: {version.stdout.strip() or version.stderr.strip()}")

    session = HelperSession(helper)
    try:
        session.wait_for(lambda e: e.get("type") == "ready", timeout=10, description="ready")
        print("[probe] helper ready; waiting for a camera device...")

        added = session.wait_for(
            lambda e: e.get("type") == "deviceAdded",
            timeout=args.timeout_seconds,
            description="deviceAdded (is the camera connected and powered on?)",
        )
        device_id = added["deviceId"]
        print(f"[probe] device: name={added.get('name')!r} transport={added.get('transport')} "
              f"serial={added.get('serial')} vid={added.get('usbVendorId')} pid={added.get('usbProductId')}")

        print("[probe] requesting catalog (may take a while on large libraries)...")
        session.send({"cmd": "catalog", "requestId": 1, "deviceId": device_id})
        catalog = session.wait_response(1, timeout=120)
        if catalog.get("type") == "error":
            print(f"[probe] catalog error: {catalog.get('code')}: {catalog.get('message')}")
            return 1
        items = catalog.get("items", [])
        print(f"[probe] catalog: {len(items)} items")
        for item in items[:20]:
            print(f"  {item.get('path')}  size={item.get('size')}  created={item.get('created')}")
        if len(items) > 20:
            print(f"  ... and {len(items) - 20} more")

        if args.download > 0:
            out_dir = os.path.abspath(args.out)
            os.makedirs(out_dir, exist_ok=True)
            failures = 0
            count = min(args.download, len(items))
            for index in range(count):
                item = items[index]
                request_id = 100 + index
                file_name = f".camera-partial-probe-{index}"
                session.send({
                    "cmd": "download",
                    "requestId": request_id,
                    "deviceId": device_id,
                    "itemId": item["itemId"],
                    "directory": out_dir,
                    "fileName": file_name,
                })
                response = session.wait_response(request_id, timeout=300)
                if response.get("type") == "error":
                    print(f"  [{index + 1}/{count}] {item.get('path')}: error {response.get('code')}: "
                          f"{response.get('message')}")
                    failures += 1
                    continue
                saved = response.get("file")
                expected = response.get("size")
                actual = os.path.getsize(saved) if saved and os.path.exists(saved) else -1
                status = "OK" if actual == expected else f"SIZE MISMATCH (reported {expected}, actual {actual})"
                if actual != expected:
                    failures += 1
                print(f"  [{index + 1}/{count}] {item.get('path')} -> {saved} ({actual} bytes) {status}")
            print(f"[probe] download check complete: {count - failures}/{count} ok")
            if failures:
                return 1
        return 0
    finally:
        session.close()
        print("[probe] helper closed (stdin EOF)")


if __name__ == "__main__":
    sys.exit(main())
