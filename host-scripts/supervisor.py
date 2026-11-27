"""Supervisor for macro-daemon.pyw.

macro-daemon.pyw started without --child (the Startup shortcut) imports this
module and runs main(); `python supervisor.py` runs main() directly. Either
way it stops any previous instance, runs the daemon as
`macro-daemon.pyw --child` and restarts it whenever it

- exits with a code other than 0 (0 is Quit from the tray menu), or
- hangs: its watchdog file goes unrefreshed for WATCHDOG_MAX_AGE seconds.

Three failures within FAILURE_WINDOW seconds mean the daemon cannot start, so
the supervisor gives up and says so in a message box instead of looping.

Logs spawns, exits, hangs and the tail of each failed run's daemon log to
%TEMP%/macropad-automator/macro-supervisor.log, the history across runs.
"""

import collections
import ctypes
import datetime
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import psutil


## Fixed, not sys.argv[0]: started as `python supervisor.py` the supervisor
## must still run the daemon, not another copy of itself.
SCRIPT = Path(__file__).resolve().parent / "macro-daemon.pyw"
LOG_BASE = Path(tempfile.gettempdir()) / "macropad-automator"
LOG_PATH = LOG_BASE / "macro-supervisor.log"
DAEMON_LOG_PATH = LOG_BASE / "macro-daemon.log"
WATCHDOG_PATH = LOG_BASE / "macro-daemon.watchdog"

EXIT_QUIT = 0               ## the daemon's code for Quit from the tray menu
FAILURE_LIMIT = 3           ## give up after this many failures...
FAILURE_WINDOW = 10         ## ...within this many seconds
RESTART_DELAY = 1
POLL_SECONDS = 1

## The daemon refreshes its watchdog file every 500 ms. Older than this means
## hung; not checked during the grace period after a start (or a resume), so a
## stale file from the previous run is not read as a hang.
WATCHDOG_MAX_AGE = 15
WATCHDOG_GRACE = 30
## A gap this long between two of our own polls means the machine slept:
## both processes were frozen, so the stale watchdog says nothing about a hang.
SUSPEND_GAP = 5

LOG_MAX_BYTES = 1_000_000
DAEMON_LOG_TAIL_LINES = 25
CREATE_NO_WINDOW = 0x08000000


def log(msg):
    ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
    try:
        LOG_BASE.mkdir(parents=True, exist_ok=True)
        if LOG_PATH.exists() and LOG_PATH.stat().st_size > LOG_MAX_BYTES:
            os.replace(LOG_PATH, LOG_PATH.with_suffix(".old.log"))
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] {msg}\n")
    except Exception:
        pass


def stop_other_instances():
    """Stop every other supervisor and daemon of this script.

    Supervisors go first: a daemon killed while its supervisor still runs
    would just be restarted by it. Our own ancestors are spared — a
    double-click starts us through the py launcher, whose command line names
    this script too."""
    me = psutil.Process()
    lineage = {me.pid} | {p.pid for p in me.parents()}
    ## A supervisor may have been started either way: as macro-daemon.pyw or
    ## as supervisor.py.
    script_names = (SCRIPT.name.lower(), Path(__file__).name.lower())

    supervisors, daemons = [], []
    for p in psutil.process_iter(["pid", "name", "cmdline"]):
        try:
            if p.info["pid"] in lineage:
                continue
            if not (p.info["name"] or "").lower().startswith(("python", "pyw")):
                continue
            args = [a.lower() for a in (p.info["cmdline"] or [])[1:]]
            if not any(a.endswith(script_names) for a in args):
                continue
            (daemons if "--child" in args else supervisors).append(p)
        except psutil.Error:
            continue

    for group in (supervisors, daemons):
        for p in group:
            try:
                log(f"Stopping previous instance pid={p.pid}")
                p.terminate()
            except psutil.Error:
                pass
        _, alive = psutil.wait_procs(group, timeout=3)
        for p in alive:
            try:
                p.kill()
            except psutil.Error:
                pass


def watchdog_age():
    try:
        return time.time() - WATCHDOG_PATH.stat().st_mtime
    except OSError:
        return None


def stop(proc):
    try:
        proc.terminate()
        proc.wait(timeout=5)
    except subprocess.TimeoutExpired:
        log(f"Terminate timed out; killing pid={proc.pid}")
        proc.kill()
        try:
            proc.wait(timeout=5)
        except Exception:
            pass
    except Exception as e:
        log(f"Error stopping daemon pid={proc.pid}: {e}")


def daemon_log_tail():
    try:
        with open(DAEMON_LOG_PATH, "r", encoding="utf-8", errors="replace") as f:
            lines = f.readlines()[-DAEMON_LOG_TAIL_LINES:]
        return "".join("    | " + line for line in lines).rstrip()
    except OSError as e:
        return f"    | (daemon log unreadable: {e})"


def run_daemon():
    """Run the daemon once. Returns (exit code or "hung", seconds it ran)."""
    started = time.monotonic()
    try:
        proc = subprocess.Popen(
            [sys.executable, str(SCRIPT), "--child"],
            cwd=str(SCRIPT.parent),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=CREATE_NO_WINDOW,
            close_fds=True,
        )
    except Exception as e:
        log(f"Failed to start daemon: {e}")
        return f"spawn failed: {e}", time.monotonic() - started
    log(f"Daemon started (pid={proc.pid})")

    grace_from = last_poll = time.time()
    while True:
        rc = proc.poll()
        if rc is not None:
            return rc, time.monotonic() - started

        now = time.time()
        if now - last_poll > SUSPEND_GAP:
            log(f"Clock jumped {now - last_poll:.0f}s (sleep/resume); hang check waits again")
            grace_from = now
        last_poll = now

        if now - grace_from > WATCHDOG_GRACE:
            age = watchdog_age()
            if age is not None and age > WATCHDOG_MAX_AGE:
                log(f"Daemon hung (watchdog {age:.0f}s old); stopping pid={proc.pid}")
                stop(proc)
                return "hung", time.monotonic() - started

        time.sleep(POLL_SECONDS)


def give_up(reason):
    log(f"Giving up: {reason}")
    try:
        ctypes.windll.user32.MessageBoxW(
            None,
            f"The macropad daemon failed {FAILURE_LIMIT} times within {FAILURE_WINDOW} s "
            f"and will not be restarted.\n\nLast failure: {reason}\n\nSee {LOG_PATH}",
            "Macropad automator",
            0x10 | 0x40000,  ## MB_ICONERROR | MB_TOPMOST
        )
    except Exception:
        pass


def main():
    """Under pythonw nobody sees a traceback, so log it before dying."""
    try:
        return supervise()
    except Exception:
        import traceback
        log(f"Supervisor crashed:\n{traceback.format_exc()}")
        return 1


def supervise():
    log(f"=== supervisor starting (pid={os.getpid()}) executable={sys.executable} ===")
    stop_other_instances()

    failures = collections.deque()
    while True:
        result, ran = run_daemon()
        if result == EXIT_QUIT:
            log(f"Daemon quit after {ran:.0f}s; supervisor exiting")
            return 0

        now = time.monotonic()
        failures.append(now)
        while failures and now - failures[0] >= FAILURE_WINDOW:
            failures.popleft()

        reason = result if isinstance(result, str) else f"exit code {result}"
        log(f"Daemon failed ({reason}) after {ran:.1f}s; "
            f"{len(failures)} failure(s) in the last {FAILURE_WINDOW}s. Daemon log tail:\n"
            f"{daemon_log_tail()}")

        if len(failures) >= FAILURE_LIMIT:
            give_up(reason)
            return 1

        time.sleep(RESTART_DELAY)


if __name__ == "__main__":
    sys.exit(main())
