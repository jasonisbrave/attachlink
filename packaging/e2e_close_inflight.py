# -*- coding: utf-8 -*-
# e2e_close_inflight.py -- hidden-window end-to-end regression (2026-12-08 oracle S1/S2).
#
# Parent process = assertion side; child processes really run setup_gui.App /
# setup_actions CLI loaded from source, with all writes redirected into a temp
# sandbox (nothing touches the repo or the real %TEMP%).
#
# Check A (S2): current version unreadable -> /ribbon-check-update --silent must
#   fail with exit code 21 ("check update failed"), never claim "already latest".
# Check B (S1, repeated --runs times): a hidden ribbon-entry GUI whose
#   check-update is still in flight (loopback manifest endpoint stalls 120s)
#   gets auto-closed via ATTACHLINK_TEST_AUTOCLOSE_MS; asserts exit code 21,
#   a log snapshot saved with CLOSED_INFLIGHT_NOTE, marker proof that the
#   worker was still alive at close time, and that NO visible TkTopLevel
#   window ever appeared.
#
# Check C (2026-12-08 follow-up): closing before the scheduled auto-check
#   (ATTACHLINK_TEST_AUTOCLOSE_MS=120 < 400ms) must also yield exit code 21
#   with a snapshot noting "no result yet" -- never 0 ("already latest").
#
# Usage: python -X utf8 packaging\e2e_close_inflight.py [--runs 5]
# Prints "pass:" / "FAIL" lines; last line "RESULT: PASS" or "RESULT: FAIL";
# exit code 0 / 1. Temp files live under AttachLink-e2e-close-* (not cleaned).

import argparse
import http.server
import json
import os
import subprocess
import sys
import tempfile
import threading
import time

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKAGING = os.path.join(REPO, "packaging")

failures = []


def report(ok, label, detail=""):
    if ok:
        print("pass: %s" % label)
    else:
        failures.append(label)
        print("FAIL: %s %s" % (label, detail))


# ---------------------------------------------------------------- loopback server
class H(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        time.sleep(120)  # stall the in-flight check-update on purpose
        self.send_response(404)
        self.end_headers()

    def log_message(self, fmt, *args):
        pass


def start_server():
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), H)
    srv.daemon_threads = True
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    return srv, "http://127.0.0.1:%d/x.json" % srv.server_address[1]


# ---------------------------------------------------------------- window counting
def visible_toplevel_hits(pid, stop_flag, hits):
    import ctypes
    import ctypes.wintypes as wt

    user32 = ctypes.windll.user32
    ENUMPROC = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)

    def on_window(hwnd, lparam):
        owner = wt.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
        if owner.value == pid and user32.IsWindowVisible(hwnd):
            buf = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(hwnd, buf, 64)
            if buf.value == "TkTopLevel":
                hits.append(1)
        return True

    while not stop_flag.is_set():
        cb = ENUMPROC(on_window)
        user32.EnumWindows(cb, 0)
        time.sleep(0.05)


# ---------------------------------------------------------------- child preparation
def child_bootstrap(out, rt):
    # Source-load the installer modules; keep every write inside the sandbox.
    os.chdir(REPO)
    sys.path.insert(0, PACKAGING)
    import setup_actions as sa
    import setup_gui as sg
    sa.exe_dir = lambda: out
    os.makedirs(os.path.join(out, "logs"), exist_ok=True)
    sa.log_file_path = lambda: os.path.join(out, "logs", "AttachLinkSetup.log")
    sys._MEIPASS = rt  # pretend PyInstaller runtime dir for payload\VERSION.txt
    return sa, sg


def run_cli_mode(out, rt, args):
    sa, sg = child_bootstrap(out, rt)
    sys.argv = ["AttachLinkSetup.exe"] + args
    sys.exit(sg.main())


def run_child_mode(out, rt, manifest_url, autoclose_ms, marker_path):
    sa, sg = child_bootstrap(out, rt)
    with open(os.path.join(rt, "payload", "VERSION.txt"), "w", encoding="utf-8") as f:
        f.write("1.0.0\n")
    orig_close = sg.App._on_close

    def patched_close(self):
        # leave evidence: state of the worker at close time
        try:
            with open(marker_path, "w", encoding="utf-8") as f:
                json.dump({
                    "worker_alive": self.worker is not None and self.worker.is_alive(),
                    "action": self.current_action,
                }, f)
        except Exception:
            pass
        return orig_close(self)

    sg.App._on_close = patched_close
    hand = sa.handle_update_handoff()
    code = sg.App(handoff=hand, ribbon_check=True).run()
    sys.exit(code)


# ---------------------------------------------------------------- parent checks
def check_a(srv, manifest_url, py, sandbox):
    out = os.path.join(sandbox, "a-out")
    rt = os.path.join(sandbox, "a-rt")
    os.makedirs(out, exist_ok=True)
    os.makedirs(os.path.join(rt, "payload"), exist_ok=True)  # NO VERSION.txt here
    env = dict(os.environ)
    env.pop("ATTACHLINK_TEST_AUTOCLOSE_MS", None)
    cmd = [py, "-X", "utf8", os.path.abspath(__file__), "--cli",
           out, rt, "/ribbon-check-update", "--silent",
           "--manifest-url", manifest_url]
    try:
        p = subprocess.run(cmd, cwd=REPO, env=env, capture_output=True,
                           timeout=60, encoding="utf-8", errors="replace")
    except subprocess.TimeoutExpired:
        report(False, "A cli exit code 21", "timed out")
        return
    stdout = p.stdout or ""
    ok = (p.returncode == 21
          and "\u68c0\u67e5\u66f4\u65b0\u5931\u8d25" in stdout  # check update failed
          and "\u5df2\u662f\u6700\u65b0\u7248\u672c" not in stdout)  # already latest
    report(ok, "A cli unreadable-version fails (21, no already-latest)",
           "rc=%r stdout=%r" % (p.returncode, stdout[:400]))


def check_b(srv, manifest_url, py, sandbox, runs, closed_note):
    import ctypes
    import ctypes.wintypes as wt

    for i in range(runs):
        out = os.path.join(sandbox, "b%d-out" % i)
        rt = os.path.join(sandbox, "b%d-rt" % i)
        marker = os.path.join(sandbox, "b%d-marker.json" % i)
        os.makedirs(os.path.join(out, "logs"), exist_ok=True)
        os.makedirs(os.path.join(rt, "payload"), exist_ok=True)
        env = dict(os.environ)
        env["ATTACHLINK_UPDATE_MANIFEST_URL"] = manifest_url
        env["ATTACHLINK_TEST_AUTOCLOSE_MS"] = "1500"
        cmd = [py, "-X", "utf8", os.path.abspath(__file__), "--child",
               out, rt, manifest_url, "1500", marker]
        t0 = time.time()
        p = subprocess.Popen(cmd, cwd=REPO, env=env,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        hits = []
        stop = threading.Event()
        watcher = threading.Thread(target=visible_toplevel_hits,
                                   args=(p.pid, stop, hits), daemon=True)
        watcher.start()
        try:
            rc = p.wait(timeout=60)
        except subprocess.TimeoutExpired:
            p.kill()
            p.wait()
            stop.set()
            report(False, "B%d run finishes < 20s" % i, "killed at 60s timeout")
            continue
        elapsed = time.time() - t0
        stop.set()
        watcher.join(timeout=2)
        label = "B%d" % i
        ok = rc == 21
        report(ok, label + " exit code 21", "rc=%r" % rc)
        report(elapsed < 20, label + " finishes < 20s", "%.1fs" % elapsed)
        try:
            with open(marker, "r", encoding="utf-8") as f:
                mk = json.load(f)
        except Exception as exc:
            mk = {}
            report(False, label + " marker exists", repr(exc))
        report(bool(mk.get("worker_alive")) and mk.get("action") == "check_update",
               label + " marker worker_alive=true action=check_update", repr(mk))
        snap = os.path.join(out, "AttachLinkSetup.log")
        ok_snap = False
        detail = "missing"
        if os.path.exists(snap):
            with open(snap, "r", encoding="utf-8", errors="replace") as f:
                content = f.read()
            ok_snap = ("AttachLink v1.0.0" in content) and (closed_note in content)
            detail = "len=%d" % len(content)
        report(ok_snap, label + " snapshot saved with in-flight note", detail)
        report(len(hits) == 0, label + " visible TkTopLevel windows == 0",
               "hits=%d" % len(hits))


def check_c(srv, manifest_url, py, sandbox, no_result_note):
    import ctypes
    import ctypes.wintypes as wt

    i = "C"
    out = os.path.join(sandbox, "c-out")
    rt = os.path.join(sandbox, "c-rt")
    marker = os.path.join(sandbox, "c-marker.json")
    os.makedirs(os.path.join(out, "logs"), exist_ok=True)
    os.makedirs(os.path.join(rt, "payload"), exist_ok=True)
    env = dict(os.environ)
    env["ATTACHLINK_UPDATE_MANIFEST_URL"] = manifest_url
    env["ATTACHLINK_TEST_AUTOCLOSE_MS"] = "120"  # earlier than the 400ms auto-check
    cmd = [py, "-X", "utf8", os.path.abspath(__file__), "--child",
           out, rt, manifest_url, "120", marker]
    p = subprocess.Popen(cmd, cwd=REPO, env=env,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    hits = []
    stop = threading.Event()
    watcher = threading.Thread(target=visible_toplevel_hits,
                               args=(p.pid, stop, hits), daemon=True)
    watcher.start()
    try:
        rc = p.wait(timeout=60)
    except subprocess.TimeoutExpired:
        p.kill()
        p.wait()
        stop.set()
        report(False, "C exit code 21 (closed before check started)",
               "killed at 60s timeout")
        return
    stop.set()
    watcher.join(timeout=2)
    report(rc == 21, "C exit code 21 (closed before check started)", "rc=%r" % rc)
    snap = os.path.join(out, "AttachLinkSetup.log")
    ok_snap = False
    detail = "missing"
    if os.path.exists(snap):
        with open(snap, "r", encoding="utf-8", errors="replace") as f:
            content = f.read()
        ok_snap = (no_result_note in content
                   and "\u5df2\u662f\u6700\u65b0\u7248\u672c" not in content)  # "already latest"
        detail = "len=%d" % len(content)
    report(ok_snap, "C snapshot has no-result note, no already-latest", detail)
    report(len(hits) == 0, "C visible TkTopLevel windows == 0", "hits=%d" % len(hits))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--runs", type=int, default=5)
    ap.add_argument("--cli", nargs=6, metavar=("OUT", "RT", "A1", "A2", "A3", "A4"))
    ap.add_argument("--child", nargs=5, metavar=("OUT", "RT", "URL", "MS", "MARKER"))
    args = ap.parse_args()

    if args.cli:
        run_cli_mode(args.cli[0], args.cli[1], args.cli[2:])
        return
    if args.child:
        run_child_mode(args.child[0], args.child[1], args.child[2],
                       int(args.child[3]), args.child[4])
        return

    # parent: assertion side; import setup_gui only for the CLOSED_INFLIGHT_NOTE constant
    closed_note = None
    try:
        sys.path.insert(0, PACKAGING)
        import setup_gui as sg
        closed_note = sg.CLOSED_INFLIGHT_NOTE
        no_result_note = sg.CLOSED_NO_RESULT_NOTE
    except Exception as exc:
        print("FAIL: cannot import setup_gui for constant: %r" % exc)
        print("RESULT: FAIL")
        return 1

    srv, manifest_url = start_server()
    sandbox = tempfile.mkdtemp(prefix="AttachLink-e2e-close-")
    py = sys.executable
    try:
        print("sandbox: %s" % sandbox)
        print("manifest: %s" % manifest_url)
        check_a(srv, manifest_url, py, sandbox)
        check_b(srv, manifest_url, py, sandbox, max(1, args.runs), closed_note)
        check_c(srv, manifest_url, py, sandbox, no_result_note)
    finally:
        srv.shutdown()
        srv.server_close()
    print("SUMMARY: %d failure(s)" % len(failures))
    print("RESULT: %s" % ("PASS" if not failures else "FAIL"))
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
