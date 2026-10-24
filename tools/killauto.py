"""Kill automation WINWORD.EXE processes (started via COM, command line has /Automation).

* `kill_automation_word()` kills ONLY the Words this Python process started (registered through
  `register()` by `wordsession.start_word`). Safe next to sibling pytest workers.
* `kill_all_automation_word()` sweeps every `/Automation` Word on the machine. Serial cleanup mode
  only: it refuses to run when SK_PARALLEL is set (a parallel worker must never touch siblings).
The owner's interactive Word has no `/Automation` and is never matched.
"""
import os
import subprocess

OWN: set[int] = set()   # automation Word pids started by this Python process

PS = ("Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" | "
      "Where-Object { $_.CommandLine -match '/Automation' } | "
      "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }")


def register(pid: int) -> None:
    OWN.add(int(pid))
    pf = os.environ.get("SK_PIDFILE")   # lets the runner clean up after a worker that was killed
    if pf:
        try:
            with open(pf, "a") as f:
                f.write(f"{int(pid)}\n")
        except OSError:
            pass


def kill_pids(pids) -> None:
    """Stop the given pids, but only those that are still `/Automation` WINWORD (pid reuse safe)."""
    ids = ",".join(str(int(p)) for p in pids)
    if not ids:
        return
    ps = (f"Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" | "
          f"Where-Object {{ $_.CommandLine -match '/Automation' -and @({ids}) -contains $_.ProcessId }} | "
          f"ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force }}")
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=False, capture_output=True)


def kill_automation_word() -> None:
    kill_pids(sorted(OWN))


def kill_all_automation_word() -> None:
    if os.environ.get("SK_PARALLEL"):
        raise RuntimeError("global automation-Word sweep refused in parallel mode")
    subprocess.run(["powershell", "-NoProfile", "-Command", PS], check=False, capture_output=True)
