"""Run the Word-driven test suite: serial phase 1, then up to N parallel pytest workers.

    python tools/run_tests.py                       full suite, 3 workers (standard)
    python tools/run_tests.py --groups "tests/test_eyd_*.py"
    python tools/run_tests.py --serial              everything in one process (old way, fallback)
    python tools/run_tests.py --light               2 workers at below-normal priority: the laptop
                                                    stays usable (entry-level laptops, other work)

Phase 1 (serial): tools/build.py, then the files that need the machine to themselves (they start
their own extra Word: a second automation Word exiting can crash a live session Word).
Phase 2: all other files in parallel workers, balanced by measured duration
(tools/test_durations.json; refresh with --update-durations). Each worker has its own --basetemp,
`-p no:cacheprovider`, its own timeout, and SK_PARALLEL=1: it never sweeps sibling Words, never
toggles AccessVBOM and attributes only the Word pid it started. This script sets AccessVBOM once
before the workers start and removes it after all of them ended (finally, also on Ctrl+C).
It holds .superpowers/word.lock for the whole run (house rules).
Exit code is non-zero when anything failed, timed out or could not be collected.
"""
from __future__ import annotations

import argparse
import datetime as dt
import fnmatch
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import winreg
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from killauto import kill_pids  # noqa: E402
from vbom import wait_exit, word_pids  # noqa: E402
from wordsession import LeftoverGuard  # noqa: E402

def _main_checkout() -> Path:
    # One lock for every checkout: a git worktree resolves to the main repo, never its own copy.
    try:
        common = subprocess.run(["git", "rev-parse", "--path-format=absolute", "--git-common-dir"],
                                cwd=ROOT, capture_output=True, text=True, check=True).stdout.strip()
        return Path(common).parent
    except (OSError, subprocess.CalledProcessError):
        return ROOT


LOCK = _main_checkout() / ".superpowers" / "word.lock"
DURATIONS = ROOT / "tools" / "test_durations.json"
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
# Serial phase: the foreign_word files (conftest collects them first for the same reason).
SERIAL_FILES = ["tests/test_build.py", "tests/test_e2e.py", "tests/test_wordsession.py",
                "tests/test_eyd_marks.py", "tests/test_eyd_nyata.py",
                "tests/test_eyd_perf.py"]   # Task 35: starts its own Word; budgets measured with no worker beside it
LIGHT = False                  # --light: below-normal priority (set in main)
DEFAULT_SECONDS_PER_KB = 1.5   # fallback weight for a file without a measured duration


# ------------------------------------------------------------------ word lock
def _automation_words() -> list[int]:
    ps = ("Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" | "
          "Where-Object { $_.CommandLine -match '/Automation' } | ForEach-Object { $_.ProcessId }")
    out = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True).stdout
    return [int(x) for x in out.split()]


def _lock_started(text: str) -> float | None:
    m = re.search(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}", text)
    return dt.datetime.fromisoformat(m.group(0)).timestamp() if m else None


def acquire_lock(task: str) -> None:
    """House-rule procedure: exclusive create; wait (30 s polls); stale only when older than 45 min
    AND no /Automation Word in 3 checks spread over >= 90 s."""
    LOCK.parent.mkdir(parents=True, exist_ok=True)
    stale_checks = 0
    while True:
        try:
            fd = os.open(LOCK, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w") as f:
                f.write(f"{task} {dt.datetime.now().isoformat(timespec='seconds')}")
            return
        except FileExistsError:
            pass
        try:
            text = LOCK.read_text()
        except OSError:
            continue
        started = _lock_started(text)
        old = started is not None and time.time() - started > 45 * 60
        if old and not _automation_words():
            stale_checks += 1
            if stale_checks >= 3:
                print(f"stale lock ({text.strip()}), taking it", flush=True)
                LOCK.unlink(missing_ok=True)
                stale_checks = 0
                continue
            time.sleep(45)
            continue
        stale_checks = 0
        print(f"waiting for word.lock ({text.strip()})", flush=True)
        time.sleep(30)


def release_lock() -> None:
    LOCK.unlink(missing_ok=True)


# ------------------------------------------------------------------ AccessVBOM
def _vbom_get():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
            return winreg.QueryValueEx(k, "AccessVBOM")[0]
    except OSError:
        return None


def _vbom_set(value) -> None:
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if value is None:
            try:
                winreg.DeleteValue(k, "AccessVBOM")
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, value)


# ------------------------------------------------------------------ planning
def select_files(patterns: list[str] | None) -> list[str]:
    allf = sorted(p.relative_to(ROOT).as_posix() for p in (ROOT / "tests").glob("test_*.py"))
    if not patterns:
        return allf
    out: list[str] = []
    for pat in patterns:
        pat = pat.replace("\\", "/")
        hits = [f for f in allf if fnmatch.fnmatch(f, pat) or fnmatch.fnmatch(f, f"tests/{pat}")]
        if not hits:
            sys.exit(f"--groups: nothing matches {pat!r}")
        out += [h for h in hits if h not in out]
    return out


def weight(f: str, durations: dict) -> float:
    if f in durations:
        return float(durations[f])
    return max(5.0, (ROOT / f).stat().st_size / 1024 * DEFAULT_SECONDS_PER_KB)


def balance(files: list[str], n: int, durations: dict) -> list[list[str]]:
    """Longest-first greedy bin packing by measured file duration."""
    bins: list[tuple[float, list[str]]] = [(0.0, []) for _ in range(min(n, len(files)) or 1)]
    for f in sorted(files, key=lambda x: -weight(x, durations)):
        i = min(range(len(bins)), key=lambda k: bins[k][0])
        bins[i] = (bins[i][0] + weight(f, durations), bins[i][1] + [f])
    return [b[1] for b in bins if b[1]]


# ------------------------------------------------------------------ running
class Job:
    def __init__(self, name: str, files: list[str], run_dir: Path, parallel: bool, timeout: int):
        self.name, self.files, self.timeout = name, files, timeout
        self.log = run_dir / f"{name}.log"
        self.junit = run_dir / f"{name}.xml"
        self.pidfile = run_dir / f"{name}.pids"
        self.basetemp = run_dir / "bt" / name
        self.parallel = parallel
        self.proc = None
        self.t0 = 0.0
        self.wall = 0.0
        self.rc: int | None = None
        self.timed_out = False
        self.counts = ""
        self.failed_lines: list[str] = []

    def start(self) -> None:
        self.basetemp.parent.mkdir(parents=True, exist_ok=True)
        env = dict(os.environ)
        env["SK_PIDFILE"] = str(self.pidfile)
        if self.parallel:
            env["SK_PARALLEL"] = "1"
        else:
            env.pop("SK_PARALLEL", None)
        cmd = [sys.executable, "-m", "pytest", "-q", "-rfE", "-p", "no:cacheprovider",
               "--basetemp", str(self.basetemp), f"--junitxml={self.junit}"] + self.files
        self.out = open(self.log, "w", encoding="utf-8", errors="replace")
        self.t0 = time.time()
        flags = subprocess.BELOW_NORMAL_PRIORITY_CLASS if LIGHT else 0
        self.proc = subprocess.Popen(cmd, cwd=ROOT, env=env, stdout=self.out, stderr=subprocess.STDOUT,
                                     creationflags=flags)

    def poll(self) -> bool:
        """True when finished."""
        if self.rc is not None:
            return True
        if self.proc.poll() is None:
            if time.time() - self.t0 > self.timeout:
                self.kill()
                self.timed_out = True
                self.rc = 124
                self.finish()
                return True
            return False
        self.rc = self.proc.returncode
        self.finish()
        return True

    def kill(self) -> None:
        if self.proc and self.proc.poll() is None:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(self.proc.pid)], capture_output=True)
        self.reap_words()

    def pids(self) -> list[int]:
        try:
            return [int(x) for x in self.pidfile.read_text().split()]
        except OSError:
            return []

    def reap_words(self) -> None:
        """Stop the Words this worker started (only those pids, only /Automation) if left behind."""
        live = word_pids()
        alive = [p for p in self.pids() if p in live]
        if alive:
            kill_pids(alive)

    def finish(self) -> None:
        self.wall = time.time() - self.t0
        self.out.close()
        text = self.log.read_text(encoding="utf-8", errors="replace")
        m = re.findall(r"^=* ?(\d+ [a-z].*?) in [\d.]+s", text, re.M)
        self.counts = m[-1] if m else ("TIMEOUT" if self.timed_out else "no summary")
        self.failed_lines = [l for l in text.splitlines() if l.startswith(("FAILED ", "ERROR "))]
        self.reap_words()


def run_jobs(jobs: list[Job], width: int) -> None:
    queue, running = list(jobs), []
    while queue or running:
        while queue and len(running) < width:
            j = queue.pop(0)
            j.start()
            running.append(j)
            print(f"  start {j.name}: {len(j.files)} file(s)", flush=True)
        for j in list(running):
            if j.poll():
                running.remove(j)
                print(f"  done  {j.name}: rc={j.rc} {j.counts} ({j.wall:.0f}s)", flush=True)
        time.sleep(1)


def read_junit_times(jobs: list[Job]) -> dict:
    import xml.etree.ElementTree as ET
    out: dict[str, float] = {}
    for j in jobs:
        try:
            for tc in ET.parse(j.junit).getroot().iter("testcase"):
                mod = tc.get("classname", "").split(".")
                name = next((m for m in mod if m.startswith("test_")), "")
                if name:
                    f = f"tests/{name}.py"
                    out[f] = out.get(f, 0.0) + float(tc.get("time", 0))
        except (OSError, ET.ParseError):
            pass
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--groups", nargs="+", metavar="GLOB", help="subset of test files, e.g. tests/test_eyd_*.py")
    ap.add_argument("--serial", action="store_true", help="one pytest process for everything (old way)")
    ap.add_argument("-n", "--workers", type=int, default=None, help="parallel workers (default 3; 2 with --light)")
    ap.add_argument("--light", action="store_true",
                    help="below-normal priority for pytest and its Words, 2 workers unless -n is given")
    ap.add_argument("--timeout", type=int, default=None, help="seconds per worker (default 590; 3600 with --serial)")
    ap.add_argument("--no-build", action="store_true", help="skip tools/build.py")
    ap.add_argument("--no-lock", action="store_true", help="caller already holds .superpowers/word.lock")
    ap.add_argument("--task", default="run_tests.py", help="name written into the lock")
    ap.add_argument("--update-durations", action="store_true", help="store measured per-file times")
    args = ap.parse_args()
    global LIGHT
    LIGHT = args.light
    if LIGHT:
        os.environ["SK_LOW_PRIORITY"] = "1"      # tools/wordsession.py start_word lowers each Word it starts
    if args.workers is None:
        args.workers = 2 if LIGHT else 3

    files = select_files(args.groups)
    serial_files = [f for f in files if f in SERIAL_FILES]
    parallel_files = [f for f in files if f not in SERIAL_FILES]
    timeout = args.timeout or (3600 if args.serial else 590)
    run_dir = Path(tempfile.gettempdir()) / "sk-tests" / dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir.mkdir(parents=True)
    try:
        durations = json.loads(DURATIONS.read_text())
    except (OSError, ValueError):
        durations = {}

    t_all = time.time()
    if not args.no_lock:
        acquire_lock(args.task)
    t_run = time.time()
    vbom_orig = _vbom_get()
    guard = LeftoverGuard("run_tests").__enter__()
    jobs: list[Job] = []
    build_rc = 0
    build_wall = 0.0
    try:
        if not args.no_build:
            print("build ...", flush=True)
            t = time.time()
            env = {k: v for k, v in os.environ.items() if k != "SK_PARALLEL"}
            build_rc = subprocess.run([sys.executable, str(ROOT / "tools" / "build.py")], cwd=ROOT, env=env,
                                      creationflags=subprocess.BELOW_NORMAL_PRIORITY_CLASS if LIGHT else 0).returncode
            build_wall = time.time() - t
            if build_rc:
                print(f"BUILD FAILED rc={build_rc}", flush=True)
        if build_rc == 0:
            if args.serial:
                jobs.append(Job("serial", files, run_dir, False, timeout))
                print(f"serial: {len(files)} files", flush=True)
                run_jobs(jobs, 1)
            else:
                p1 = [Job("phase1", serial_files, run_dir, False, timeout)] if serial_files else []
                jobs = list(p1)
                if p1:
                    print(f"phase 1 (serial): {', '.join(serial_files)}", flush=True)
                    run_jobs(p1, 1)
                if parallel_files:
                    bins = balance(parallel_files, args.workers, durations)
                    p2 = [Job(f"w{i + 1}", b, run_dir, True, timeout) for i, b in enumerate(bins)]
                    jobs += p2
                    print(f"phase 2 ({len(p2)} parallel workers, {len(parallel_files)} files)", flush=True)
                    _vbom_set(1)    # once, before the workers; they never toggle it
                    run_jobs(p2, len(p2))
    except KeyboardInterrupt:
        print("interrupted", flush=True)
        build_rc = build_rc or 130
    finally:
        for j in jobs:
            if j.proc is not None and j.rc is None:
                j.kill()
        try:
            wait_exit([p for j in jobs for p in j.pids()], 60000)
        except Exception:
            pass
        _vbom_set(vbom_orig)        # absent again, also after a failure or Ctrl+C
        guard.cleanup()
        if not args.no_lock:
            release_lock()

    wall = time.time() - t_all
    print("\n=== summary ===")
    if not args.no_build:
        print(f"build: {'ok' if build_rc == 0 else 'FAILED'} ({build_wall:.0f}s)")
    bad = build_rc != 0
    for j in jobs:
        ok = j.rc == 0
        bad |= not ok
        print(f"{j.name}: {'PASS' if ok else 'FAIL'} rc={j.rc} {j.counts} wall={j.wall:.0f}s files={len(j.files)}")
        for l in j.failed_lines[:30]:
            print("   " + l)
        if not ok:
            print(f"   log: {j.log}")
    print(f"total wall (without lock wait): {time.time() - t_run:.0f}s; logs in {run_dir}")
    if args.update_durations and not bad:
        times = read_junit_times(jobs)
        if times:
            durations.update({k: round(v, 1) for k, v in times.items() if k in files})
            DURATIONS.write_text(json.dumps(dict(sorted(durations.items())), indent=1) + "\n")
            print(f"durations written to {DURATIONS}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
