#!/usr/bin/env python3
"""Wire-protocol behavior tests (no camera): error codes, validation ordering, EOF semantics."""
import json, subprocess, sys, time

def run_session(binary, lines, wait=0.8):
    proc = subprocess.Popen([binary, "serve"], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    out = []
    import threading
    def reader():
        for raw in proc.stdout:
            out.append(raw.decode().strip())
    t = threading.Thread(target=reader, daemon=True)
    t.start()
    for line in lines:
        proc.stdin.write(line.encode() + b"\n")
        proc.stdin.flush()
        time.sleep(wait)
    proc.stdin.close()
    proc.wait(timeout=8)
    time.sleep(0.2)
    return out

def main():
    binary = sys.argv[1]
    results = []

    # E1: invalid JSON -> badRequest with null requestId
    out = run_session(binary, ['{"cmd":"catalog"'])
    errs = [json.loads(l) for l in out if '"error"' in l]
    ok = any(e.get("code") == "badRequest" and e.get("requestId") is None for e in errs)
    results.append({"test": "E1 badjson-badrequest-nullid", "pass": ok, "errs": errs[:1]})

    # E2: unknown cmd -> badRequest with echo requestId
    out = run_session(binary, ['{"cmd":"deleteEverything","requestId":7,"deviceId":"x"}'])
    errs = [json.loads(l) for l in out if '"error"' in l]
    ok = any(e.get("code") == "badRequest" and e.get("requestId") == 7 for e in errs)
    results.append({"test": "E2 unknown-cmd", "pass": ok})

    # E3: catalog unknown device -> notFound
    out = run_session(binary, ['{"cmd":"catalog","requestId":3,"deviceId":"nope"}'])
    errs = [json.loads(l) for l in out if '"error"' in l]
    ok = any(e.get("code") == "notFound" for e in errs)
    results.append({"test": "E3 unknown-device-notFound", "pass": ok})

    # E4: download with traversal fileName -> badRequest (validation before device lookup)
    out = run_session(binary, ['{"cmd":"download","requestId":4,"deviceId":"nope","itemId":"a","directory":"/tmp","fileName":"../evil"}'])
    errs = [json.loads(l) for l in out if '"error"' in l]
    ok = any(e.get("code") == "badRequest" for e in errs)
    results.append({"test": "E4 bad-filename", "pass": ok})

    # E5: error code vocabulary unchanged: collect all codes observed anywhere
    vocab = set()
    for r in [run_session(binary, ['{"cmd":"catalog","requestId":9,"deviceId":"z"}'])]:
        for l in r:
            if '"error"' in l:
                vocab.add(json.loads(l)["code"])
    allowed = {"deviceGone","timeout","downloadFailed","notFound","badRequest","sessionFailed","notAuthorized"}
    ok = vocab <= allowed
    results.append({"test": "E5 error-vocab-subset", "pass": ok, "seen": sorted(vocab)})

    for r in results:
        print(json.dumps(r))
    print("ALL PASS" if all(r["pass"] for r in results) else "FAILURES PRESENT")
    sys.exit(0 if all(r["pass"] for r in results) else 1)

main()
