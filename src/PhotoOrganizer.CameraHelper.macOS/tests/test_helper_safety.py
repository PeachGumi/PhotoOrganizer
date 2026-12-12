#!/usr/bin/env python3
"""Reproduction/safety tests for photoorganizer-camera-helper serve mode (no camera needed)."""
import json
import os
from pathlib import Path
import platform
import signal
import subprocess
import sys
import tempfile
import time

def read_ready(proc, timeout=5.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        line = proc.stdout.readline()
        if not line:
            raise RuntimeError("stdout closed before ready")
        obj = json.loads(line)
        if obj.get("type") == "ready":
            return obj
    raise RuntimeError("no ready within timeout")

def wait_exit(proc, timeout):
    deadline = time.time() + timeout
    while time.time() < deadline:
        rc = proc.poll()
        if rc is not None:
            return rc
        time.sleep(0.05)
    return None

def t1_eof_clean(binary):
    proc = subprocess.Popen([binary, "serve"], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    read_ready(proc)
    proc.stdin.close()
    rc = wait_exit(proc, 8.0)
    if rc is None:
        proc.kill()
    proc.wait()
    return {"test": "T1 eof-clean", "exit_rc": rc, "pass": rc is not None}

def t2_eof_after_command(binary):
    proc = subprocess.Popen([binary, "serve"], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    read_ready(proc)
    proc.stdin.write(b'{"cmd":"catalog","requestId":1,"deviceId":"no-such-device"}\n')
    proc.stdin.flush()
    time.sleep(0.3)
    proc.stdin.close()
    rc = wait_exit(proc, 8.0)
    if rc is None:
        proc.kill()
    proc.wait()
    return {"test": "T2 eof-after-command", "exit_rc": rc, "pass": rc is not None}

MIDDLEMAN = r"""
import subprocess, sys, time
binary = sys.argv[1]
proc = subprocess.Popen([binary, "serve"], stdin=sys.stdin, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
print(proc.pid, flush=True)
while True:
    time.sleep(1)
"""

def t3_parent_death(binary):
    middleman = subprocess.Popen(
        [sys.executable, "-c", MIDDLEMAN, binary],
        stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    line = middleman.stdout.readline()
    helper_pid = int(line.strip())
    time.sleep(0.5)
    # middleman dies; helper keeps a copy of the pipe read end, test keeps the write end open
    # -> helper's stdin does NOT EOF. Only parent-death detection can reap it.
    middleman.kill()
    middleman.wait()
    deadline = time.time() + 15.0
    exited = False
    last_alive_elapsed = None
    start = time.time()
    while time.time() < deadline:
        try:
            os.kill(helper_pid, 0)
            last_alive_elapsed = time.time() - start
        except ProcessLookupError:
            exited = True
            break
        time.sleep(0.2)
    if not exited:
        try:
            os.kill(helper_pid, signal.SIGKILL)
        except ProcessLookupError:
            exited = True
    return {"test": "T3 parent-death", "helper_pid": helper_pid,
            "exited_without_eof": exited,
            "seconds_alive_after_parent_death": last_alive_elapsed,
            "pass": exited}

EOF_FIXTURE = r"""
extension HelperEngine {
    func exerciseEOF(_ scenario: String) {
        if scenario != "idle" {
            queue = [PendingRequest(requestId: 2, deviceId: "fixture", kind: .catalog)]
        }
        if scenario == "normal" {
            pumpQueue()
            exit(0)
        }
        if scenario == "busy" {
            active = PendingRequest(requestId: 1, deviceId: "fixture", kind: .catalog)
        }
        notifyStdinEOF()
        notifyStdinEOF()
    }
}

HelperEngine().exerciseEOF(CommandLine.arguments[1])
RunLoop.current.run(until: Date().addingTimeInterval(3))
exit(1) // Shutdown should exit before the run loop deadline (except the normal control).
"""


def test_eof_does_not_pump_queued_request():
    source = Path(__file__).resolve().parents[1] / "main.swift"
    # Instrument the real queue take, before the device lookup so no camera is needed.
    engine, marker, _ = source.read_text(encoding="utf-8").partition("// MARK: - エントリポイント")
    take = "        let next = queue.removeFirst()\n"
    assert marker and engine.count(take) == 1, "Swift fixture anchors changed"
    engine = engine.replace(take, take + '        emit(["type": "pump", "requestId": next.requestId])\n')
    with tempfile.TemporaryDirectory(prefix="po-helper-eof-fixture-") as scratch:
        fixture = Path(scratch) / "main.swift"
        executable = Path(scratch) / "eof-fixture"
        fixture.write_text(engine + EOF_FIXTURE, encoding="utf-8")
        subprocess.run([
            "xcrun", "swiftc", "-O", "-warnings-as-errors",
            "-target", f"{platform.machine()}-apple-macos13.0",
            "-framework", "ImageCaptureCore", "-o", executable, fixture,
        ], check=True, timeout=60)
        cases = {}
        for scenario in ("busy", "idle", "normal"):
            proc = subprocess.run([executable, scenario], stdout=subprocess.PIPE,
                                  check=True, timeout=5)
            cases[scenario] = [json.loads(line) for line in proc.stdout.splitlines()]

    ok = cases == {
        "busy": [
            {"type": "error", "requestId": 1, "code": "badRequest",
             "message": "stdin closed while request in flight"},
            {"type": "error", "requestId": 2, "code": "badRequest",
             "message": "stdin closed before request started"},
        ],
        "idle": [],
        "normal": [
            {"type": "pump", "requestId": 2},
            {"type": "error", "requestId": 2, "code": "deviceGone",
             "message": "device no longer present"},
        ],
    }
    return {"test": "T4 EOF does not pump queued request", "pass": ok, "cases": cases}


def main():
    binary = sys.argv[1]
    results = [t1_eof_clean(binary), t2_eof_after_command(binary), t3_parent_death(binary),
               test_eof_does_not_pump_queued_request()]
    for r in results:
        print(json.dumps(r))
    ok = all(r["pass"] for r in results)
    print("ALL PASS" if ok else "FAILURES PRESENT")
    sys.exit(0 if ok else 1)

if __name__ == "__main__":
    main()
