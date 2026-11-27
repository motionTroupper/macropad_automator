import os
import sys

## Started without --child (the Startup shortcut does that), this script is
## only the supervisor: supervisor.py runs a copy of it with --child and
## restarts it when it dies or hangs. Dispatched before anything else so the
## supervisor neither redirects the daemon's log nor loads its dependencies.
if __name__ == "__main__" and "--child" not in sys.argv[1:]:
    sys.path.insert(0, os.path.dirname(os.path.abspath(sys.argv[0])))
    import supervisor
    sys.exit(supervisor.main())

import time
import pystray
from pystray import MenuItem as item, Icon

import serial
from serial.tools import list_ports
import queue

from PIL import Image
import threading
import pygetwindow as gw

import win32api
import win32gui
import win32con
import win32com
import win32com.client
import win32process

import json
import re
import shlex
from pathlib import Path
import datetime
import subprocess
import keyboard

import ctypes
import ctypes.wintypes
import psutil
import uuid
import traceback
import socket
import atexit
import faulthandler
import tempfile
import winreg

## Optional: without it the OBS automation reports itself off instead of
## taking the whole daemon down.
try:
    import obsws_python as obsws
except ImportError:
    obsws = None


program_name_pattern = r'[^a-z0-9._\-\s]'
normalize_program_name_re = re.compile(program_name_pattern, re.IGNORECASE)   


try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2) # 2 = PROCESS_PER_MONITOR_DPI_AWARE
except Exception:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1) # 1 = PROCESS_SYSTEM_DPI_AWARE
    except Exception:
        ctypes.windll.user32.SetProcessDPIAware()

## --- Feature flags --------------------------------------------------------
## Verbose logging: per-window-event prints (config lookups, macropad sends,
## layout changes). Off for normal operation; flip True when diagnosing.
debug = False

## Diagnostic threads: heartbeat (every-2s thread census) and the hidden-window
## Windows broadcast listener (DISPLAYCHANGE/POWERBROADCAST/...). Both purely
## informative — leave off unless you're hunting a freeze/crash.
DIAGNOSTICS_ENABLED = False

## --- Paths ----------------------------------------------------------------
base_path = Path(sys.argv[0]).resolve().parent
os.chdir(base_path)

## Logs and the watchdog file live under %TEMP%/macropad-automator so the
## script's working directory stays clean and supervisor.py sees the same
## paths without having to coordinate.
log_base = Path(tempfile.gettempdir()) / "macropad-automator"
log_base.mkdir(parents=True, exist_ok=True)


class _TimestampedWriter:
    def __init__(self, fp, console=None):
        self._fp = fp
        ## When launched from a terminal (python.exe) we also tee to the
        ## original console stream so logs are visible live without tailing
        ## the file. Under pythonw there is no console and `console` is None,
        ## so we silently write only to the file.
        self._console = console
        self._lock = threading.Lock()
        self._partial = ""
    def write(self, s):
        if not s:
            return
        try:
            with self._lock:
                self._partial += s
                if "\n" in self._partial:
                    lines = self._partial.split("\n")
                    self._partial = lines.pop()
                    ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
                    for line in lines:
                        stamped = f"[{ts}] {line}\n"
                        self._fp.write(stamped)
                        if self._console is not None:
                            try:
                                self._console.write(stamped)
                            except Exception:
                                pass
                    ## Force OS-level flush so a sudden process termination
                    ## cannot swallow the last few lines.
                    try:
                        self._fp.flush()
                        os.fsync(self._fp.fileno())
                    except Exception:
                        pass
                    if self._console is not None:
                        try:
                            self._console.flush()
                        except Exception:
                            pass
        except Exception:
            pass
    def flush(self):
        try:
            with self._lock:
                self._fp.flush()
                if self._console is not None:
                    try:
                        self._console.flush()
                    except Exception:
                        pass
        except Exception:
            pass
    def fileno(self):
        return self._fp.fileno()
    def isatty(self):
        return False


## "w" so each daemon run starts with a fresh log. The supervisor relaunches
## us on death, so accumulated history just makes it harder to find the
## latest cause; cross-run history lives in macro-supervisor.log instead.
## The previous run's log is kept as macro-daemon.prev.log, so the cause of a
## crash survives the restart that follows it.
try:
    os.replace(log_base / "macro-daemon.log", log_base / "macro-daemon.prev.log")
except OSError:
    pass
_log_fp = open(log_base / "macro-daemon.log", "w", buffering=1, encoding="utf-8", errors="replace")
## Capture the original console streams before reassigning; these are None
## under pythonw (no console) and a real stream when launched from a terminal.
sys.stdout = _TimestampedWriter(_log_fp, console=sys.__stdout__)
sys.stderr = _TimestampedWriter(_log_fp, console=sys.__stderr__)

## Dumps a Python traceback to the log if the interpreter dies from a C-level
## fault (segfault, abort, access violation). Crucial under pythonw where the
## OS would otherwise swallow the crash silently.
faulthandler.enable(file=_log_fp, all_threads=True)


@atexit.register
def _log_exit():
    print(f"=== atexit: interpreter shutting down (pid={os.getpid()}) ===")
    try:
        _log_fp.flush()
    except Exception:
        pass


def _sys_excepthook(exctype, value, tb):
    print("=== UNHANDLED EXCEPTION (main thread) ===")
    traceback.print_exception(exctype, value, tb)


def _thread_excepthook(args):
    if issubclass(args.exc_type, SystemExit):
        return
    thread_name = args.thread.name if args.thread else "?"
    print(f"=== UNHANDLED EXCEPTION in thread '{thread_name}' ===")
    traceback.print_exception(args.exc_type, args.exc_value, args.exc_traceback)


sys.excepthook = _sys_excepthook
threading.excepthook = _thread_excepthook
print(f"=== macro-daemon starting (pid={os.getpid()}) ===")


latest_uuid = None

serial_port = None
serial_lock = threading.Lock()
serial_queue = queue.Queue()

APP_OVERRIDES = {}
ZONE_DEFINITIONS = {}
BORDER_OFFSET = {}
HARDWARE_ID_MAP = {}   ## every location's monitors merged, plus the laptop panel
LOCATIONS = {}         ## name -> {monitors, inactivity_budget, on_enter, on_exit}
LAPTOP_MONITORS = {}   ## panels belonging to no location; they trigger nothing
CURRENT_LOCATION = None
THEME_CONFIG = {}      ## {poll, statuses: {home|office|solo|other -> light|dark}}
TEAMS_RECORDING_TOP = 0
TEAMS_RECORDING_LEFT = 0
TEAMS_TOP = 0
TEAMS_LEFT = 0
## Pixel slack when matching a live Teams window against the stored zone
## corner. A DPI-aware, multi-process window can settle a couple of pixels off
## the requested position, so exact equality is too brittle. The two Teams
## zones (recording vs paused) are a full monitor-third apart, so this slack
## can never make one match the other.
TEAMS_ZONE_MATCH_TOLERANCE = 20
## OBS automation settings (zones.json -> "obs")
OBS_CONFIG = {}
icon_global = None

current_tray_layout = None
current_program_hwnd = None
current_program = None

## Cycle of zones for ctrl+win+left / ctrl+win+right (loaded from zones.json -> "cycle")
ZONE_CYCLE = [
    "left-top",
    "left-top+mid",
    "left-full",
    "left-mid",
    "left-mid+bottom",
    "left-bottom",
    "top-left",
    "top-full",
    "top-right",
    "laptop-left",
    "laptop-full",
    "laptop-right",
]
ZONE_CYCLE_RESET_SECONDS = 5
WINDOW_ZONE_INDEX = {}        ## hwnd -> last index in ZONE_CYCLE
WINDOW_ZONE_LAST_PRESS = {}   ## hwnd -> last hotkey timestamp (monotonic)

LAYOUT_MAP = {
    0x4090409: {
        "code":"0x04090409",
        "name":"US English",
        "icon":"us.png"
    },
    0x40a0c0a: {
        "code":"0x040a0c0a",
        "name":"Spanish (Spain)",
        "icon":"es.png"
    }
}

## Programs whose layout we always force, regardless of APP_LAYOUTS state.
## Useful for Electron/WebView2 hosts (Teams, the new Outlook, ...) where in-
## process layout detection is unreliable — we'd rather guarantee a layout
## than let stale or partial signals win. Substring match against the lower-
## cased active program name.
FORCE_LAYOUT_BY_SUBSTRING = {
    'ateams': 0x040a0c0a,   # Spanish (Spain)
}


def force_layout_for_program(active_program):
    if not active_program:
        return None
    name = active_program.lower()
    for substring, hkl in FORCE_LAYOUT_BY_SUBSTRING.items():
        if substring in name:
            return hkl
    return None

## Windows Event Hook constants
EVENT_SYSTEM_FOREGROUND = 0x0003
WINEVENT_OUTOFCONTEXT = 0x0000
EVENT_OBJECT_NAMECHANGE = 0x800C

## Used to filter SetWinEventHook callbacks to actual window events
## (idObject=OBJID_WINDOW, idChild=CHILDID_SELF). Without this filter
## NAMECHANGE fires for every UI element in the system — toolbars, list
## items, icons — which is a huge amount of work for nothing.
OBJID_WINDOW = 0
CHILDID_SELF = 0

## Define the callback function type
WinEventProcType = ctypes.WINFUNCTYPE(
    None, 
    ctypes.wintypes.HANDLE, 
    ctypes.wintypes.DWORD, 
    ctypes.wintypes.HWND, 
    ctypes.wintypes.LONG, 
    ctypes.wintypes.LONG, 
    ctypes.wintypes.DWORD, 
    ctypes.wintypes.DWORD
)

## Load app layouts from json file
PERSIST_APP_LAYOUTS = True
LAYOUT_DROP_DAYS = 30
APP_LAYOUTS_FILE = "./app_layouts.json"

## Load existing layouts if persistence is enabled
if PERSIST_APP_LAYOUTS and os.path.exists(APP_LAYOUTS_FILE):
    with open(APP_LAYOUTS_FILE, 'r') as file:
        APP_LAYOUTS = json.load(file)
        ## Remove layouts not used in the last 30 days
        cutoff_date = datetime.datetime.now() - datetime.timedelta(days=LAYOUT_DROP_DAYS)
        APP_LAYOUTS = {app: data for app, data in APP_LAYOUTS.items() if 'last_used' in data and datetime.datetime.fromisoformat(data['last_used']) >= cutoff_date}
else:
    APP_LAYOUTS = {}

running_config={}       ## Current active configuration
macropad_config={}      ## Last sent configuration to macropad
all_configurations={}   ## All loaded configurations
all_configurations_version=None
all_configurations_keys=[]  ## Keys of all_configurations, sorted; cached on reload
toggles={}              ## Toggles state


DISPLAY_DEVICE_ACTIVE = 0x00000001


def monitor_device(adapter_name):
    """The monitor device currently driven by `adapter_name` (\\\\.\\DISPLAYn).

    An adapter keeps a record of every monitor it ever drove, and after a
    hot-plug (docking, a USB hub coming and going) entry 0 can be one of those
    stale, inactive records. Reading entry 0 blindly then reported a monitor
    that is no longer there, and window moves went to the old layout until the
    daemon was restarted. Prefer the entry flagged active; fall back to entry 0
    only when none is."""
    first = None
    index = 0
    while True:
        try:
            device = win32api.EnumDisplayDevices(adapter_name, index, 0)
        except Exception:
            break
        if not device or not device.DeviceID:
            break
        if first is None:
            first = device
        if device.StateFlags & DISPLAY_DEVICE_ACTIVE:
            return device
        index += 1
    if first is None:
        raise RuntimeError(f"no monitor device for {adapter_name}")
    return first


def print_monitor_ids():
    print("\n--- SCANNING MONITORS ---")
    monitors = win32api.EnumDisplayMonitors()
    for i, (hMonitor, hdc, rect) in enumerate(monitors):
        monitor_info = win32api.GetMonitorInfo(hMonitor)
        adapter_name = monitor_info['Device']

        try:
            device_id = monitor_device(adapter_name).DeviceID
            print(f"Monitor {i}:")
            print(f"  Handle: {hMonitor}")
            print(f"  Adapter: {adapter_name}")
            print(f"  DeviceID: {device_id}")
            print(f"  Work area: {monitor_info['Work']}")
        except Exception as e:
            print(f"  Error reading ID: {e}")
    print("---------------------------------------\n")

def active_monitors():
    monitors = win32api.EnumDisplayMonitors()
    active_monitors = []
    for hMonitor, hdc, rect in monitors:
        try:
            monitor_info = win32api.GetMonitorInfo(hMonitor)
            adapter_name = monitor_info['Device']
            real_device_id = monitor_device(adapter_name).DeviceID
            active_monitors.append((real_device_id.split('\\')[1], tuple(monitor_info['Work'])))
        except Exception as e:
            print(f"Error obtaining monitor information: {e}")
    return active_monitors


def load_zones_config():
    global ZONE_DEFINITIONS, HARDWARE_ID_MAP, BORDER_OFFSET, APP_OVERRIDES, ZONE_CYCLE
    global LOCATIONS, LAPTOP_MONITORS, OBS_CONFIG, THEME_CONFIG
    try:
        with open("zones.json", "r") as f:
            data = json.load(f)
            ZONE_DEFINITIONS = data.get("areas", {})
            APP_OVERRIDES = data.get("app_overrides", {})
            LOCATIONS = data.get("locations", {})
            LAPTOP_MONITORS = data.get("laptop_monitors", {})
            OBS_CONFIG = data.get("obs", {})
            THEME_CONFIG = data.get("theme", {})

            ## Monitors are declared per location, but the alias lookup the zone
            ## code does is location-agnostic: flatten every location plus the
            ## laptop panel into one map so get_monitor_rect_by_alias keeps
            ## behaving exactly as it did with the old flat hardware_mapping.
            HARDWARE_ID_MAP = dict(LAPTOP_MONITORS)
            for location in LOCATIONS.values():
                HARDWARE_ID_MAP.update(location.get("monitors", {}))

            cycle = data.get("cycle")
            if isinstance(cycle, list) and cycle:
                ZONE_CYCLE = cycle

            hostname = socket.gethostname()
            offset_key = f"offsets-{hostname}"
            BORDER_OFFSET = data.get(offset_key, data.get("offsets-default", {}))

            print(f"Loaded {len(ZONE_DEFINITIONS)} zones, {len(HARDWARE_ID_MAP)} hardware monitors, cycle of {len(ZONE_CYCLE)} zones, locations {list(LOCATIONS)}, theme {THEME_CONFIG or 'off'}.")
    except Exception as e:
        print(f"Error loading zones.json: {e}")

def get_monitor_rect_by_alias(target_alias):

    # Lookup the monitor rectangle by its alias
    global HARDWARE_ID_MAP
    target_hw_id_part = None
    active_monitors_list = active_monitors()
    for hw_id, alias in HARDWARE_ID_MAP.items():
        # Allow same monitor with multiple indices
        hw_id = hw_id.split('_')[0]  

        # Discard monitors that are not currently active
        if hw_id not in [dev_id for dev_id, _ in active_monitors_list]:
            continue
        # Look for the target
        if alias == target_alias:
            target_hw_id_part = hw_id
            break
    
    ## Try to find the monitor by its hardware ID part
    if target_hw_id_part:
        for dev_id, work_rect in active_monitors_list:
            if target_hw_id_part in dev_id:
                # ¡Encontrado el legítimo dueño!
                return work_rect
            
    # If not found, try to fallback to any unknown monitor
    if target_alias: 
        print(f"Monitor oficial para '{target_alias}' no encontrado. Buscando monitor extraño...")
        
        ## Same `_N` normalization as above: `PHLC17B_0` names the attached
        ## `PHLC17B`, so it must not count as an unknown monitor here.
        known_ids = {hw_id.split('_')[0] for hw_id in HARDWARE_ID_MAP}
        for dev_id, work_rect in active_monitors_list:
            # Is this monitor 'dev_id' one of my known ones?
            is_known = False
            for kid in known_ids:
                if kid in dev_id:
                    is_known = True
                    break
            
            if not is_known:
                print(f"FALLBACK: Asignando monitor desconocido ({dev_id}) a '{target_alias}'")
                return work_rect

    print(f"Monitor para '{target_alias}' no encontrado ni reemplazable.")
    return None


def zone_target_rect(zone_key, app_name=None, quiet=False):
    """Where a window would land in `zone_key`, as (x, y, w, h), or None when
    the zone's start monitor is not connected.

    Split out of move_window_to_zone because the Teams watcher needs to know
    where a zone *is* without moving anything into it: the OBS automation has
    to recognise a Teams window sitting in an OBS zone even on a run where the
    daemon never moved it there (a supervisor restart mid-meeting)."""

    zone = ZONE_DEFINITIONS.get(zone_key)
    if not zone:
        if not quiet: print(f"Zona {zone_key} no existe")
        return None

    # GET START MONITOR (REQUIRED) ---
    start_rect = get_monitor_rect_by_alias(zone['monitor'])
    if not start_rect:
        if not quiet: print(f"Start monitor '{zone['monitor']}' not found.")
        return None

    # GET END MONITOR (OPTIONAL / FALLBACK) ---
    end_alias = zone.get('monitor_end', zone['monitor'])
    end_rect = get_monitor_rect_by_alias(end_alias)

    # FALLBACK:
    if end_rect:
        # Home scenario: Both monitors exist
        # Calculate the union of both monitors as canvas
        s_left, s_top, s_right, s_bottom = start_rect
        e_left, e_top, e_right, e_bottom = end_rect

        canvas_left = min(s_left, e_left)
        canvas_top = min(s_top, e_top)
        canvas_right = max(s_right, e_right)
        canvas_bottom = max(s_bottom, e_bottom)
        # print(f"Dual Monitor Mode: {zone['monitor']} -> {end_alias}")
    else:
        # Work scenario: The end monitor is not connected
        # Gracefully degrade: The total canvas is ONLY the start monitor
        canvas_left, canvas_top, canvas_right, canvas_bottom = start_rect
        if not quiet:
            print(f"Single Monitor Fallback: '{end_alias}' not detected. Using only '{zone['monitor']}'.")

    canvas_width = canvas_right - canvas_left
    canvas_height = canvas_bottom - canvas_top

    # CALCULATE COORDINATES ---
    # Percentages are applied over the calculated canvas (whether dual or single)
    raw_x = canvas_left + int(canvas_width * (zone['min_x'] / 100))
    raw_y = canvas_top + int(canvas_height * (zone['min_y'] / 100))

    raw_x2 = canvas_left + int(canvas_width * (zone['max_x'] / 100))
    raw_y2 = canvas_top + int(canvas_height * (zone['max_y'] / 100))

    raw_w = raw_x2 - raw_x
    raw_h = raw_y2 - raw_y

    # APPLY BORDER CORRECTION AND OVERRIDES ---
    app_adj = APP_OVERRIDES.get((app_name or "").lower(), {})

    return (raw_x + BORDER_OFFSET["x"] + app_adj.get("x", 0),
            raw_y + BORDER_OFFSET["y"] + app_adj.get("y", 0),
            raw_w + BORDER_OFFSET["w"] + app_adj.get("w", 0),
            raw_h + BORDER_OFFSET["h"] + app_adj.get("h", 0))


def move_window_to_zone(zone_key):
    global TEAMS_RECORDING_TOP, TEAMS_RECORDING_LEFT, BORDER_OFFSET, APP_OVERRIDES, TEAMS_LEFT, TEAMS_TOP

    zone = ZONE_DEFINITIONS.get(zone_key)
    if not zone:
        print(f"Zona {zone_key} no existe")
        return

    hwnd = win32gui.GetForegroundWindow()
    if not hwnd: return

    # --- RESTORE IF MAXIMIZED OR MINIMIZED ---
    placement = win32gui.GetWindowPlacement(hwnd)
    is_maximized = (placement[1] == win32con.SW_SHOWMAXIMIZED)
    is_minimized = (placement[1] == win32con.SW_SHOWMINIMIZED)

    if is_maximized or is_minimized:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

    target = zone_target_rect(zone_key, app_name=get_active_window()[0])
    if not target:
        return
    final_x, final_y, final_w, final_h = target

    # EXECUTE
    try:
        ## Move twice on purpose. When a window crosses to a monitor with a
        ## different DPI scale, Windows fires WM_DPICHANGED *during* the move
        ## and rescales the window, so a single MoveWindow lands it in the
        ## right spot but too small. The first call settles the window on the
        ## target monitor (and thus its DPI); the second applies the final
        ## size at that DPI. On a same-monitor move the second call is a
        ## harmless no-op.
        win32gui.MoveWindow(hwnd, final_x, final_y, final_w, final_h, True)
        win32gui.MoveWindow(hwnd, final_x, final_y, final_w, final_h, True)
        win32gui.SetForegroundWindow(hwnd)

        ## Record where the window ACTUALLY ended up, not where we asked it to
        ## go. A DPI-aware target (Teams is WebView2/multi-process) can settle
        ## a few pixels off `final_x/final_y` after the WM_DPICHANGED reflow,
        ## and check_teams_window matches these against the live window rect —
        ## so storing the requested coords would make the (tolerant) match miss.
        actual_left, actual_top, _, _ = win32gui.GetWindowRect(hwnd)

        if zone.get("is_teams_recording_zone", False):
            TEAMS_RECORDING_LEFT = actual_left
            TEAMS_RECORDING_TOP = actual_top

        if zone.get("is_teams_zone", False):
            TEAMS_LEFT = actual_left
            TEAMS_TOP = actual_top

    except Exception as e:
        print(f"Error: {e}")



def toggle_monitor_timeout(spec):
    """Toggle the display-off idle timeout between two values (minutes),
    applied to both AC (plugged) and DC (battery) power states.

    `spec` is "low,high" (e.g. "5,30"). The current value is read from the
    active power scheme rather than kept in memory, so the toggle survives a
    daemon restart."""
    CREATE_NO_WINDOW = 0x08000000
    try:
        low_str, high_str = spec.split(",")
        low, high = int(low_str), int(high_str)
    except Exception as e:
        print(f"Invalid IDLE spec '{spec}': {e}")
        return

    try:
        out = subprocess.run(
            ["powercfg", "/query", "SCHEME_CURRENT", "SUB_VIDEO", "VIDEOIDLE"],
            capture_output=True, text=True, creationflags=CREATE_NO_WINDOW,
        ).stdout
        m = re.search(r"Current AC Power Setting Index:\s*0x([0-9a-fA-F]+)", out)
        current_min = int(m.group(1), 16) // 60 if m else None
    except Exception as e:
        print(f"Error querying monitor timeout: {e}")
        current_min = None

    ## Switch to `high` only when we are currently at `low`; anything else
    ## (unknown, or already high) drops back to `low`.
    target = high if current_min == low else low

    try:
        for opt in ("monitor-timeout-ac", "monitor-timeout-dc"):
            subprocess.run(
                ["powercfg", "-change", opt, str(target)],
                creationflags=CREATE_NO_WINDOW,
            )
        print(f"Monitor idle timeout set to {target} min (was {current_min})")
    except Exception as e:
        print(f"Error setting monitor timeout: {e}")


def open_window(regexp_filter):
    """Launch the program a key is bound to. Always a fresh one.

    This used to hunt for an existing window of the same executable and
    minimize+restore it to raise it, only spawning a second instance when the
    window was already focused. Raising windows is what alt-tab is for, and the
    heuristic got in the way more often than it helped.

    Whether "fresh" means a new tab or a new window is not this function's
    business — it is an argument of the program itself, so it lives in the
    command configured for each entry (`wt -w 0` vs `wt -w new`,
    `chrome --new-tab` vs `--new-window`)."""

    ## Configs address programs as "XX,name"; only the name half is used.
    if ',' in regexp_filter:
        regexp_filter = regexp_filter.split(',')[1]

    programs = running_config.get('programs', {})
    if regexp_filter not in programs:
        print (f"Program {regexp_filter} was not recognized")
        return

    program_name = programs[regexp_filter]['program']
    print (f"Launching program {program_name}")

    ## Launching used to go through the shell as `start <cmd>`, which spawned a
    ## visible cmd.exe on every keypress. ShellExecute resolves the program the
    ## same way `start` does -- honouring both PATH and the App Paths registry
    ## key, which is the only thing that makes a bare "chrome.exe" resolve --
    ## and never creates a console. Plain CreateProcess would not find Chrome.
    parts = shlex.split(program_name, posix=False)
    if not parts:
        print(f"Empty command configured for {regexp_filter}")
        return

    executable, arguments = parts[0].strip('"'), " ".join(parts[1:])
    try:
        os.startfile(executable, arguments=arguments)
    except OSError as e:
        print(f"Could not launch {program_name}: {e}")


def lookup_config(window_title):
    global all_configurations, all_configurations_version, all_configurations_keys, toggles

    try:
        config_version = datetime.datetime.fromtimestamp(Path("./config.json").stat().st_mtime)

        ## Reload (and re-sort keys) only when config.json has actually changed.
        ## On steady state this is a single stat() call per focus change.
        if config_version != all_configurations_version:
            all_configurations_version = config_version
            with open("./config.json", 'r') as file:
                all_configurations = json.load(file)
            all_configurations_keys = sorted(all_configurations.keys(), key=len, reverse=False)
            print(f"Loaded {len(all_configurations_keys)} config keys: {all_configurations_keys}")

        new_config = {
            "window": None,
            "colors": {},
            "keys": {}
        }
        for config_key in all_configurations_keys:
            if re.search(config_key, window_title, re.IGNORECASE) or config_key == '.':
                debug and print(f"{config_key} matched for {window_title}")
                if not new_config['window']:
                    new_config['window'] = config_key

                for key, value in all_configurations[config_key]['keys'].items():
                    new_config['keys'][key]=value

                for key, value in all_configurations[config_key]['colors'].items():
                    new_config['colors'][key]=value

                for key, value in all_configurations[config_key].get('toggles',{}).items():
                    toggle = toggles.setdefault(key, {})
                    toggle['config'] = value
                    toggle.setdefault('pos', 0)

                if (all_configurations[config_key]).get('symbols',None):
                    new_config['symbols'] = all_configurations[config_key]['symbols'] 

                if (all_configurations[config_key]).get('layout',None):
                    new_config['layout']=all_configurations[config_key]['layout']

                if (all_configurations[config_key]).get('programs',None):
                    new_config['programs']=all_configurations[config_key]['programs']
                
                if (all_configurations[config_key]).get('layouts',None):
                    new_config['layouts']=all_configurations[config_key]['layouts']

        return new_config
    except Exception as e:
        print(f"Error loading json: {e}")
        traceback.print_exc()
        
    
    return {
        "window": window_title,
        "colors": {},
        "keys": {}
    }

def type_chars(cadena):
    global latest_uuid
    if '#NEW_UUID#' in cadena:
        latest_uuid=str(uuid.uuid4())
        cadena = cadena.replace('#NEW_UUID#','')

    if '#UUID#' in cadena:
        if not latest_uuid:
            latest_uuid=str(uuid.uuid4())
        cadena = cadena.replace("#UUID#",latest_uuid)
    keyboard.write(cadena)

def toggle_key(toggle_name):
    global toggles, running_config

    print ("toggle key called for "+toggle_name)

    cur_pos = toggles[toggle_name].get('pos',0)
    options = toggles[toggle_name]['config']
    num_options = len(options)
    next_pos = (cur_pos+1) % num_options
    toggles[toggle_name]['pos']=next_pos
    next_leds = toggles[toggle_name]['config'][next_pos]['color']
    next_strokes = toggles[toggle_name]['config'][next_pos]['strokes']
    next_key = toggles[toggle_name]['config'][next_pos]['key']

    print (f"Toggling {toggle_name} to position {next_pos} with key {next_key}, strokes {next_strokes} and leds {next_leds}")

    for stroke in next_strokes:
        print (f"Pressing {stroke}")
        keyboard.press(stroke)
        time.sleep(0.05)
        keyboard.release(stroke)

    running_config['colors'][next_key]=next_leds
    send_command_to_macropad(running_config)


## Get the current active window title and process name
def get_active_window():
    window = win32gui.GetForegroundWindow()
    if not window:
        return None, None

    window_title = win32gui.GetWindowText(window)
    _, pid = win32process.GetWindowThreadProcessId(window)

    try:
        executable = psutil.Process(pid).name()
    except psutil.NoSuchProcess:
        return None, None

    return executable, window_title


def active_program_name():
    try:
        active_program, active_window = get_active_window()
    except Exception:
        active_program, active_window = None, None

    if not active_program:
        active_program = 'explorer.exe'
    if not active_window:
        active_window = ''

    active_program = re.sub(normalize_program_name_re, '', active_program.lower()).strip()[:50]
    active_window = re.sub(normalize_program_name_re, '', active_window.lower()).strip()[:50]

    if active_program == 'chrome.exe':
        active_program = active_window.split(' - ')[0]
    elif active_program == 'msrdc.exe':
        active_program = active_window
    elif active_program == 'code.exe':
        ## VS Code, like Chrome, is one process hosting many tabs, so the process
        ## name alone can't tell a Claude conversation from a code editor.
        ## Identify by the tab (the window title's first segment) with a
        ## 'vscode ' prefix: each tab gets its own APP_LAYOUTS entry and keeps
        ## whatever layout you set for it (config's 'vscode' -> EN by default;
        ## switch a Claude tab to ES once and it sticks).
        active_program = 'vscode ' + active_window.split(' - ')[0]

    return active_program

def send_command_to_macropad(command_dict):
    global serial_port, macropad_config

    ## Avoid spamming the macropad with identical configs on every window
    ## focus event. This is also where the `Sending command` print used to
    ## spam the log; gated behind `debug`.
    if command_dict == macropad_config:
        debug and print("Configuration unchanged, skipping macropad send")
        return

    macropad_config = command_dict.copy()
    with serial_lock:
        debug and print("Sending command to macropad")
        command = json.dumps(macropad_config) + '\n'
        try:
            serial_port.write(command.encode())
            serial_port.flush()
        except Exception as e:
            print(f"Serial write failed: {e}")

def setup_program_macropad(active_program):
    global running_config
    debug and print(f"Setting up macropad for program: {active_program}")
    running_config = lookup_config(active_program)
    send_command_to_macropad(running_config)

def get_app_layout(active_program):
    global APP_LAYOUTS

    ## Use the program the switch was decided on (passed in), never re-resolved
    ## here — re-resolving used to race and hand back the wrong program.

    ## Forced layouts (e.g. Teams) win over anything saved in APP_LAYOUTS.
    forced = force_layout_for_program(active_program)
    if forced is not None:
        debug and print(f"Forcing layout {LAYOUT_MAP.get(forced,{}).get('name', '?')} for {active_program}")
        return forced

    if active_program in APP_LAYOUTS:
        app_layout = APP_LAYOUTS[active_program]['layout']
        APP_LAYOUTS[active_program]['last_used'] = datetime.datetime.now().isoformat()
    else:
        app_layout = running_config.get('layouts', {}).get(running_config.get('layout', current_tray_layout), current_tray_layout)
        APP_LAYOUTS[active_program]= {
            "layout": app_layout,
            "last_used": datetime.datetime.now().isoformat()
        }
    debug and print(f"Layout for {active_program} is {LAYOUT_MAP.get(app_layout,{}).get('name', 'Unknown')}")
    return app_layout

def setup_program_layout(active_program):
    debug and print(f"Setting up layout for program: {active_program}")

    ## Get required layout
    required_layout_id = get_app_layout(active_program)
    if not required_layout_id:
        debug and print("No layout required")
        return
    
    ## Get current layout
    hwnd = win32gui.GetForegroundWindow()
    thread_id = ctypes.windll.user32.GetWindowThreadProcessId(hwnd, None)
    if not hwnd:
        print ("No active window found")
        return
    
    ## Post layout
    win32gui.PostMessage(
        hwnd, win32con.WM_INPUTLANGCHANGEREQUEST, 0, required_layout_id
    )

    ## Check and try with send if needed
    current_layout = ctypes.windll.user32.GetKeyboardLayout(thread_id)
    if current_layout == required_layout_id:
        ## Wait a bit
        time.sleep(0.05)

        ## Verify change and retry with SendMessage if needed
        current_layout = ctypes.windll.user32.GetKeyboardLayout(thread_id)
        if current_layout != required_layout_id:
            win32gui.SendMessage(hwnd, win32con.WM_INPUTLANGCHANGEREQUEST, 0, required_layout_id)

    change_tray_icon_layout(required_layout_id)


def setup_program(active_program, hwnd):
    global current_program, current_program_hwnd
    print(f"Switching to program: {active_program}")
    ## Mark the new program BEFORE applying its layout. setup_program_layout is
    ## slow (posts the layout change and redraws the tray icon) and the keyboard
    ## monitor runs concurrently: if current_program still pointed at the OLD
    ## program when the monitor saw the new layout land, it saved that layout
    ## under the old program (e.g. EN under the Claude tab on a tab switch).
    ## Setting it first attributes the observed change to the right program.
    current_program = active_program
    current_program_hwnd = hwnd
    setup_program_macropad(active_program)
    setup_program_layout(active_program)


## CircuitPython with usb_cdc.enable(console=True, data=True) exposes two COM
## ports: the REPL console on USB interface 0 and the data channel code.py
## listens on (usb_cdc.data) on interface 2.
MACROPAD_DATA_INTERFACE = "MI_02"


def find_macropad_data_port():
    """The COM port of the macropad's data channel.

    Windows hands out COM numbers per interface and can renumber them when the
    board moves to another USB port, so a hard-coded COMx ends up pointing at
    the REPL console instead — the macropad then ignores everything we send.
    The interface number is the stable part; the registry maps it to whatever
    COM name the port has today."""
    for port in list_ports.comports():
        if port.vid is None:
            continue
        base = rf"SYSTEM\CurrentControlSet\Enum\USB\VID_{port.vid:04X}&PID_{port.pid:04X}&{MACROPAD_DATA_INTERFACE}"
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, base) as key:
                for i in range(winreg.QueryInfoKey(key)[0]):
                    try:
                        with winreg.OpenKey(key, winreg.EnumKey(key, i) + r"\Device Parameters") as params:
                            if winreg.QueryValueEx(params, "PortName")[0] == port.device:
                                return port.device
                    except OSError:
                        continue
        except OSError:
            continue
    return None


def serial_port_initialize():
    global serial_port
    ## Initialize serial port
    if serial_port:
        serial_port.close()
        serial_port = None
    port_name = find_macropad_data_port()
    if not port_name:
        raise serial.SerialException("macropad data port not found")
    serial_port = serial.Serial(port_name, 115200, timeout=1)
    print(f"Serial port {port_name} initialized.")


def resend_macropad_config(reason):
    """Push the current program's key layout again, even when unchanged.

    The macropad comes back from a re-enumeration (it may hang off the same
    USB hub as the monitors) with its default layout, while macropad_config
    still says it holds ours, so the regular send would skip it."""
    global macropad_config
    if not running_config:
        return
    print(f"Resending macropad layout ({reason})")
    macropad_config = {}
    send_command_to_macropad(running_config)

# Función principal que monitorea el cambio de window 
def monitor_macropad():
    global serial_port

    threading.Thread(target=process_serial_queue, daemon=True).start()

    while True:
        try:
            if serial_port and serial_port.is_open:
                line = serial_port.readline().decode('utf-8').strip()
                if line:
                    data = json.loads(line) 
                    serial_queue.put(data)
            else:
                serial_port_initialize()
                resend_macropad_config("macropad reconnected")
        except Exception as ex:
            print(f"Serial port error: {ex}")
            ## The macropad resets itself on USB:EXPOSE / USB:HIDE, which
            ## re-enumerates the device and leaves our handle pointing at
            ## something that no longer exists. pyserial cannot tell: `is_open`
            ## only records that we opened the object, not that the handle is
            ## still valid, so the loop above would never take the reopen
            ## branch and the daemon stayed deaf until restarted. Dropping the
            ## port here is what makes the next pass reopen it.
            try:
                serial_port.close()
            except Exception:
                pass
            serial_port = None
            time.sleep(2)

def enter_suspend_state(data):
    print ("Entering suspend state as requested by macropad")

    code_hibernate = data['code'][6]
    code_critical = data['code'][7]
    code_wakeup = data['code'][8]

    if code_hibernate=='0' and code_critical=='1' and code_wakeup=='0':
        ## Sleep monitor
        ctypes.windll.user32.SendMessageW(
            0xFFFF,  # HWND_BROADCAST
            0x0112,  # WM_SYSCOMMAND
            0xF170,  # SC_MONITORPOWER
            2        # monitor off
        )
    else:
        ## Sleep system
        ctypes.windll.powrprof.SetSuspendState(int(code_hibernate), int(code_critical), int(code_wakeup))


def process_serial_queue():
    global serial_queue

    while True:
        data = serial_queue.get()
        print(f"{data} received")
        if data['code'][:5]=='OPEN:':
            app = data['code'][5:]
            print(f"Told to open [{app}]")
            open_window(app)
        elif data['code'][:5]=='TYPE:':
            to_type = data['code'][5:]
            print(f"Told to type {to_type}")
            type_chars(to_type)
        elif data['code'][:7]=='TOGGLE:':
            toggle_name = data['code'][7:]
            toggle_key(toggle_name)
        elif data['code'][:7]=='SCREEN:':
            screen_code = data['code'][7:]
            move_window_to_zone(screen_code)
        elif data['code'][:6]=='SLEEP:':
            enter_suspend_state(data)
        elif data['code'][:5]=='IDLE:':
            toggle_monitor_timeout(data['code'][5:])
        elif data['code'][:6]=='THEME:':
            apply_theme_command(data['code'][6:])


# Function to quit the application
## Exit codes the supervisor reads: QUIT ends it, anything else is a failure
## and gets the daemon restarted.
EXIT_QUIT = 0
EXIT_TRAY_LOST = 3
QUIT_REQUESTED = False


def quit(icon, item):
    global QUIT_REQUESTED
    QUIT_REQUESTED = True
    icon.stop()

def chat_title(title):
    parts = [part.strip() for part in title.split("|")]
    for i, part in enumerate(parts):
        if part == "Bosonit" and i > 0:
            return parts[i - 1]
    return None

def at_teams_zone(window, zone_top, zone_left):
    ## A zone corner of (0, 0) means "never set this run" — don't match stray
    ## windows sitting near the screen origin against an unconfigured zone.
    if zone_top == 0 and zone_left == 0:
        return False
    return (abs(window.top - zone_top) <= TEAMS_ZONE_MATCH_TOLERANCE and
            abs(window.left - zone_left) <= TEAMS_ZONE_MATCH_TOLERANCE)


## --- OBS ------------------------------------------------------------------
## One OBS instance covers both jobs that used to need two. Its virtual camera
## is pinned to the camera scene (scene collection key "virtual-camera":
## {"type2": 1, "scene": ...}, where 1 is VCamOutputType::SceneOutput), which
## leaves the program feed free to be a different scene — and the program feed
## is what gets recorded. Because there is exactly one process to talk to, the
## daemon can own its lifetime: bring it up when Teams enters an OBS zone,
## take it down when Teams leaves.
##
## Control goes over obs-websocket instead of global hotkeys: a successful
## connect is the only trustworthy "OBS is ready" signal after a launch, and
## StopRecord hands back the real output path.

OBS_FAILED = object()          ## obs_call's "the request did not happen"
OBS_OWNED_ENV = "MACROPAD_OBS" ## marks an OBS this daemon started
obs_client = None
obs_client_lock = threading.RLock()
obs_unavailable_logged = False


def obs_enabled():
    """False when OBS automation cannot run at all — no config block, or the
    websocket client is missing. Logged once, not once per poll."""
    global obs_unavailable_logged
    reason = None
    if obsws is None:
        reason = "obsws-python is not installed (pip install obsws-python)"
    elif not OBS_CONFIG:
        reason = "zones.json has no 'obs' block"
    if reason:
        if not obs_unavailable_logged:
            print(f"OBS automation disabled: {reason}")
            obs_unavailable_logged = True
        return False
    return True


def obs_websocket_credentials():
    """Port and password come from obs-websocket's own config file, not from
    zones.json: zones.json is tracked in git, and OBS already stores that
    secret in APPDATA. One source, and nothing to keep in sync."""
    configured = OBS_CONFIG.get("websocket_config")
    path = Path(configured) if configured else (
        Path(os.environ["APPDATA"]) / "obs-studio" / "plugin_config" / "obs-websocket" / "config.json")
    with open(path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    if not cfg.get("server_enabled"):
        print(f"Warning: obs-websocket server is disabled in {path}")
    return cfg.get("server_port", 4455), cfg.get("server_password", "")


def obs_process():
    """The running obs64.exe, or None."""
    wanted = OBS_CONFIG.get("executable", "obs64.exe").lower()
    for p in psutil.process_iter(["pid", "name"]):
        try:
            if (p.info["name"] or "").lower() == wanted:
                return p
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return None


def obs_is_ours(proc):
    """Whether we may close this OBS: only one we started ourselves.

    The marker is an environment variable rather than a command line flag
    because OBS parses its own argv, and it is not our place to feed it a flag
    it does not know. Reading it back from the process means ownership
    survives a daemon restart — the supervisor can relaunch us mid-meeting and
    we still know whose OBS that is."""
    try:
        return OBS_OWNED_ENV in proc.environ()
    except (psutil.Error, OSError) as e:
        print(f"Could not read the OBS environment ({e}); treating it as not ours")
        return False


def obs_connect(timeout):
    """Connect and authenticate, retrying until `timeout` seconds have passed.

    This doubles as the readiness wait after a launch: OBS binds the websocket
    only once its frontend is up, which is what a fixed sleep could only ever
    guess at."""
    global obs_client
    try:
        port, password = obs_websocket_credentials()
    except Exception as e:
        print(f"Could not read the obs-websocket config: {e}")
        return None

    host = OBS_CONFIG.get("host", "localhost")
    deadline = time.monotonic() + timeout
    last_error = None
    while True:
        try:
            client = obsws.ReqClient(host=host, port=port, password=password, timeout=5)
            version = client.get_version()
            print(f"OBS websocket connected (OBS {version.obs_version}, websocket {version.obs_web_socket_version})")
            obs_client = client
            return client
        except Exception as e:
            last_error = e
            if time.monotonic() >= deadline:
                print(f"OBS websocket unreachable after {timeout}s: {last_error}")
                return None
            time.sleep(0.5)


def obs_call(action):
    """Run `action(client)`, reconnecting once if the socket is stale (OBS was
    restarted by hand, or closed and reopened since we last spoke to it).
    Returns OBS_FAILED when the request could not be made."""
    global obs_client
    if not obs_enabled():
        return OBS_FAILED

    with obs_client_lock:
        for attempt in (1, 2):
            client = obs_client or obs_connect(OBS_CONFIG.get("connect_timeout", 5))
            if not client:
                return OBS_FAILED
            try:
                return action(client)
            except Exception as e:
                print(f"OBS request failed (attempt {attempt}): {e}")
                try:
                    client.disconnect()
                except Exception:
                    pass
                obs_client = None
        return OBS_FAILED


def obs_disconnect():
    global obs_client
    with obs_client_lock:
        if obs_client:
            try:
                obs_client.disconnect()
            except Exception:
                pass
            obs_client = None


def obs_set_webcam_visible(visible):
    """Show/hide the webcam item inside the camera scene. The macropad still
    toggles this by OBS hotkey; the daemon only sets the initial state, which
    is hidden — the same net effect the old show-then-hide hotkey pair had."""
    scene = OBS_CONFIG.get("camera_scene")
    source = OBS_CONFIG.get("webcam_source")
    if not scene or not source:
        return
    item = obs_call(lambda c: c.get_scene_item_id(scene, source))
    if item is OBS_FAILED:
        return
    obs_call(lambda c: c.set_scene_item_enabled(scene, item.scene_item_id, visible))


def obs_ensure_running():
    """Make sure OBS is up, reachable and in Teams shape. True when it is
    ready to take commands."""
    if not obs_enabled():
        return False

    proc = obs_process()
    if proc:
        print(f"OBS is already running (pid {proc.pid}, ours={obs_is_ours(proc)})")
    else:
        bin_dir = OBS_CONFIG.get("bin_dir")
        executable = str(Path(bin_dir) / OBS_CONFIG.get("executable", "obs64.exe"))
        args = [
            executable,
            "--profile", OBS_CONFIG["profile"],
            "--collection", OBS_CONFIG["collection"],
            "--scene", OBS_CONFIG["program_scene"],
            "--startvirtualcam",          ## camera live as early as possible
            "--minimize-to-tray",         ## never steal focus from the meeting
            "--disable-updater",
            "--disable-missing-files-check",
        ]
        try:
            ## Two things matter here. cwd: obs64.exe resolves its locale,
            ## plugins and data relative to its own bin directory and will not
            ## start without it. env: the ownership marker, so we only ever
            ## close an OBS we started. And no --multi on purpose — OBS then
            ## enforces a single instance itself.
            subprocess.Popen(
                args,
                cwd=bin_dir,
                env=dict(os.environ, **{OBS_OWNED_ENV: "1"}),
                creationflags=subprocess.CREATE_NO_WINDOW,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            print(f"Launched OBS [{OBS_CONFIG['profile']} / {OBS_CONFIG['collection']}]")
        except Exception as e:
            print(f"Could not launch OBS: {e}")
            return False

    if not obs_connect(OBS_CONFIG.get("ready_timeout", 40)):
        return False

    if obs_call(lambda c: c.set_current_program_scene(OBS_CONFIG["program_scene"])) is OBS_FAILED:
        return False

    status = obs_call(lambda c: c.get_virtual_cam_status())
    if status is OBS_FAILED:
        return False
    if not status.output_active:
        obs_call(lambda c: c.start_virtual_cam())
        print("OBS virtual camera started")

    obs_set_webcam_visible(False)
    return True


def obs_start_recording():
    status = obs_call(lambda c: c.get_record_status())
    if status is OBS_FAILED:
        return
    if not status.output_active:
        obs_call(lambda c: c.start_record())
        print("OBS recording started")
    elif status.output_paused:
        obs_call(lambda c: c.resume_record())
        print("OBS recording resumed")


def obs_pause_recording():
    status = obs_call(lambda c: c.get_record_status())
    if status is OBS_FAILED:
        return
    if status.output_active and not status.output_paused:
        obs_call(lambda c: c.pause_record())
        print("OBS recording paused")


def obs_stop_recording(base_name):
    """Stop the recording and file it under `base_name`.

    StopRecord returns the path OBS actually wrote, which is why the old
    "rename Videos\\latest.mp4 in a retry loop" dance — and the
    FilenameFormatting=latest + OverwriteIfExists profile trick behind it —
    is gone. The retries that remain are only for the moment where OBS still
    holds the file handle open."""
    status = obs_call(lambda c: c.get_record_status())
    if status is OBS_FAILED or not status.output_active:
        return

    response = obs_call(lambda c: c.stop_record())
    if response is OBS_FAILED:
        print("OBS did not accept the stop request; the recording is still running")
        return
    source = Path(getattr(response, "output_path", "") or "")
    print(f"OBS recording stopped: {source}")

    ## Wait for the output to actually close before touching the file.
    for _ in range(int(OBS_CONFIG.get("stop_timeout", 30)) * 2):
        status = obs_call(lambda c: c.get_record_status())
        if status is OBS_FAILED or not status.output_active:
            break
        time.sleep(0.5)

    if not source.name:
        print("OBS reported no output path; nothing to file")
        return

    captures = Path(OBS_CONFIG.get("captures_dir") or source.parent)
    target = captures / f"{base_name}{source.suffix}"
    last_error = None
    for _ in range(int(OBS_CONFIG.get("move_timeout", 30))):
        try:
            captures.mkdir(parents=True, exist_ok=True)
            os.replace(source, target)
            print(f"Recording filed as {target}")
            return
        except FileNotFoundError:
            print(f"Recording {source} is not there any more")
            return
        except OSError as e:
            last_error = e
            time.sleep(1)
    print(f"Gave up moving {source} to {target}: {last_error}")


def obs_windows(pid):
    """Top level windows belonging to `pid`."""
    found = []

    def collect(hwnd, _):
        try:
            if win32process.GetWindowThreadProcessId(hwnd)[1] == pid:
                found.append(hwnd)
        except Exception:
            pass
        return True

    win32gui.EnumWindows(collect, None)
    return found


def obs_shutdown():
    """Stop the virtual camera and close OBS — only if it is ours.

    Order matters: the recording is already stopped by the caller, because a
    recording that dies with the process is a truncated file. The close is a
    WM_CLOSE first; terminate/kill are the escalation for an OBS that will not
    go (both safe now that nothing is being written)."""
    if not obs_enabled():
        return

    status = obs_call(lambda c: c.get_virtual_cam_status())
    if status is not OBS_FAILED and status.output_active:
        obs_call(lambda c: c.stop_virtual_cam())
        print("OBS virtual camera stopped")

    obs_disconnect()

    proc = obs_process()
    if not proc:
        return
    if not obs_is_ours(proc):
        print(f"Leaving OBS (pid {proc.pid}) open: this daemon did not start it")
        return

    for hwnd in obs_windows(proc.pid):
        try:
            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        except Exception:
            pass

    try:
        proc.wait(timeout=OBS_CONFIG.get("close_timeout", 15))
        print("OBS closed")
        return
    except psutil.TimeoutExpired:
        print("OBS ignored the close request; terminating")
    except psutil.Error:
        return

    for step in (proc.terminate, proc.kill):
        try:
            step()
            proc.wait(timeout=5)
            print("OBS closed")
            return
        except psutil.TimeoutExpired:
            continue
        except psutil.Error:
            return


def refresh_teams_zone_corners():
    """Recompute the OBS zone corners from zones.json.

    move_window_to_zone stores the corner a window actually landed on, but
    only for zones it was asked to move something into during this run — the
    globals start at (0, 0), and at_teams_zone refuses to match those. Without
    this the automation would never fire on a run where the daemon did not
    move Teams itself, which is exactly the mid-meeting restart case. Also
    keeps the corners honest across a dock/undock."""
    global TEAMS_RECORDING_TOP, TEAMS_RECORDING_LEFT, TEAMS_TOP, TEAMS_LEFT

    for zone_key, zone in ZONE_DEFINITIONS.items():
        if not (zone.get("is_teams_recording_zone") or zone.get("is_teams_zone")):
            continue
        rect = zone_target_rect(zone_key, quiet=True)
        if not rect:
            continue
        if zone.get("is_teams_recording_zone"):
            TEAMS_RECORDING_LEFT, TEAMS_RECORDING_TOP = rect[0], rect[1]
        else:
            TEAMS_LEFT, TEAMS_TOP = rect[0], rect[1]


def check_teams_window():
    """Follow the Teams window in and out of the OBS zones.

    Zone         -> what OBS does
    recording    -> virtual camera live, recording running
    camera       -> virtual camera live, recording paused
    neither      -> recording stopped and filed, OBS closed

    OBS used to be two instances the user had to start by hand, driven blind
    by global hotkeys. Now entering a zone launches it and leaving both closes
    it."""
    print("Starting Teams window monitor")

    poll = OBS_CONFIG.get("poll", 1)
    state = None                ## None | "camera" | "recording"
    recording_name = None
    absent_polls = 0
    corners_refreshed = None

    while True:
        try:
            ## Slow beat, not once at startup: monitors come and go.
            if corners_refreshed is None or time.monotonic() - corners_refreshed > 30:
                refresh_teams_zone_corners()
                corners_refreshed = time.monotonic()

            detected = None
            detected_title = None
            for window in gw.getAllWindows():
                title = window.title or ""
                if "teams" not in title.lower():
                    continue
                if at_teams_zone(window, TEAMS_RECORDING_TOP, TEAMS_RECORDING_LEFT):
                    detected, detected_title = "recording", title
                    break   ## the recording zone wins over the camera one
                if at_teams_zone(window, TEAMS_TOP, TEAMS_LEFT):
                    detected, detected_title = "camera", title

            ## Teams drops out of its zone while it is being moved, and while
            ## a meeting window replaces a chat window. Tearing OBS down for
            ## that would cost the recording, so only a sustained absence
            ## counts as having left.
            if detected is None and state is not None:
                absent_polls += 1
                if absent_polls * poll < OBS_CONFIG.get("close_grace", 5):
                    time.sleep(poll)
                    continue
            else:
                absent_polls = 0

            if detected and state is None:
                if obs_enabled():
                    if not obs_ensure_running():
                        ## Retry on the next tick rather than pretend we are up.
                        time.sleep(poll)
                        continue
                recording_name = f"{datetime.datetime.now().strftime('%Y%m%d_%H%M')}_{chat_title(detected_title) or 'Meeting'}"
                print(f"Teams entered the {detected} zone: {recording_name}")

            if detected == "recording" and state != "recording":
                obs_start_recording()
            elif detected == "camera" and state == "recording":
                obs_pause_recording()
            elif detected is None and state is not None:
                print("Teams left the OBS zones")
                obs_stop_recording(recording_name or datetime.datetime.now().strftime('%Y%m%d_%H%M_Meeting'))
                obs_shutdown()
                recording_name = None

            state = detected

        except Exception as e:
            print(f"Teams monitor error: {e}")
            traceback.print_exc()

        time.sleep(poll)


def heartbeat():
    tick = 0
    while True:
        time.sleep(2)
        tick += 1
        try:
            alive = [t.name for t in threading.enumerate() if t.is_alive()]
            print(f"[heartbeat#{tick}] alive threads={alive}")
        except Exception as e:
            print(f"[heartbeat] error: {e}")


def watchdog():
    """Refreshes a dedicated file every 500 ms; supervisor.py watches its
    mtime to detect a hung daemon. Uses its own file handle (no shared lock)
    and skips fsync — the OS updates mtime on write, which is all the
    supervisor checks via stat()."""
    watchdog_path = log_base / "macro-daemon.watchdog"
    while True:
        try:
            with open(watchdog_path, "w", encoding="utf-8") as f:
                f.write(datetime.datetime.now().isoformat())
        except Exception:
            pass
        time.sleep(0.5)


def system_event_listener():
    """Hidden window that logs critical Windows broadcast messages so we can
    see what Windows is sending around the time the process dies (monitor
    disconnect, power transition, end-session, etc.)."""
    WM_DISPLAYCHANGE   = 0x007E
    WM_POWERBROADCAST  = 0x0218
    WM_DEVICECHANGE    = 0x0219
    WM_QUERYENDSESSION = 0x0011
    WM_ENDSESSION      = 0x0016
    WM_SETTINGCHANGE   = 0x001A

    NAMES = {
        WM_DISPLAYCHANGE: "DISPLAYCHANGE",
        WM_POWERBROADCAST: "POWERBROADCAST",
        WM_DEVICECHANGE: "DEVICECHANGE",
        WM_QUERYENDSESSION: "QUERYENDSESSION",
        WM_ENDSESSION: "ENDSESSION",
        WM_SETTINGCHANGE: "SETTINGCHANGE",
    }

    def wndproc(hwnd, msg, wparam, lparam):
        if msg in NAMES:
            print(f"[winevt] {NAMES[msg]} wparam=0x{wparam:X} lparam=0x{lparam & 0xFFFFFFFF:X}")
            try:
                _log_fp.flush()
                os.fsync(_log_fp.fileno())
            except Exception:
                pass
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    try:
        wc = win32gui.WNDCLASS()
        wc.lpfnWndProc = wndproc
        wc.lpszClassName = "MacropadDaemonEventSink"
        wc.hInstance = win32api.GetModuleHandle(None)
        class_atom = win32gui.RegisterClass(wc)
        hwnd = win32gui.CreateWindow(
            class_atom, "MacropadDaemonEventSink", 0, 0, 0, 0, 0, 0, 0,
            wc.hInstance, None
        )
        print(f"[winevt] hidden event window created hwnd={hwnd}")
        win32gui.PumpMessages()
    except Exception as e:
        print(f"[winevt] listener died: {e}")
        traceback.print_exc()


def run_wsl_command(cmd):
    try:
        CREATE_NO_WINDOW = 0x08000000
        subprocess.Popen(
            ["wsl", "--"] + cmd,
            creationflags=CREATE_NO_WINDOW,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
        )
        print(f"WSL command launched: {' '.join(cmd)}")
    except Exception as e:
        print(f"Error running WSL command {cmd}: {e}")


def monitor_power_state():
    print("Starting power state monitor")
    last_plugged = None
    while True:
        try:
            battery = psutil.sensors_battery()
            if battery is not None:
                plugged = bool(battery.power_plugged)
                if last_plugged is None:
                    last_plugged = plugged
                    print(f"Initial power state: {'plugged' if plugged else 'unplugged'}")
                elif plugged != last_plugged:
                    if plugged:
                        print("Charger connected -> starting geoserver container")
                        run_wsl_command(["docker", "container", "start", "geoserver"])
                    else:
                        print("Charger disconnected -> stopping geoserver container")
                        run_wsl_command(["docker", "container", "stop", "geoserver"])
                    last_plugged = plugged
        except Exception as e:
            print(f"Error monitoring power state: {e}")
        time.sleep(2)


## --- Location tracking -----------------------------------------------------
## Monitors are declared per location in zones.json. The active location is
## whichever one owns a currently attached monitor; the laptop panel belongs to
## no location, so working from the lid alone keeps the last known location
## rather than clearing it. A change runs the old location's `on_exit` commands
## and then the new one's `on_enter`.
LOCATION_FILE = "./location.json"
LOCATION_POLL_SECONDS = 10


def load_persisted_location():
    """Location left behind by a previous run.

    Persisted because supervisor.py restarts the daemon: without it, coming
    back up with only the laptop panel attached would leave no location at all,
    and we could not tell whether a location's scripts had already run."""
    try:
        with open(LOCATION_FILE, 'r') as f:
            return json.load(f).get("location")
    except FileNotFoundError:
        return None
    except Exception as e:
        print(f"Location: could not read {LOCATION_FILE}: {e}")
        return None


def persist_location(location):
    try:
        with open(LOCATION_FILE, 'w') as f:
            json.dump({"location": location,
                       "updated": datetime.datetime.now().isoformat()}, f, indent=4)
    except Exception as e:
        print(f"Location: could not write {LOCATION_FILE}: {e}")


def detect_location():
    """Location owning the attached monitors, or None when none of them is
    claimed by one — laptop panel only, or hardware nobody declared.

    With monitors of two locations attached, the one contributing more of them
    wins; on a tie we return None so the caller keeps the current location
    instead of flip-flopping between the two."""
    try:
        attached = {dev_id for dev_id, _ in active_monitors()}
    except Exception as e:
        print(f"Location: could not enumerate monitors: {e}")
        return None

    scores = {}
    for name, location in LOCATIONS.items():
        ## Same `_N` normalization as get_monitor_rect_by_alias: the suffix
        ## tells two heads of one model apart, which is irrelevant to identity.
        ## Count DISTINCT physical monitors, not declared keys — `PHLC17B_0`
        ## and `PHLC17B_1` are one monitor, and counting both would let a
        ## location win a tie purely by declaring more aliases.
        declared = {hw_id.split('_')[0] for hw_id in location.get("monitors", {})}
        hits = len(declared & attached)
        if hits:
            scores[name] = hits

    if not scores:
        return None

    best = max(scores.values())
    winners = [name for name, hits in scores.items() if hits == best]
    if len(winners) > 1:
        print(f"Location: ambiguous — {winners} tied on {best} monitors, keeping current")
        return None
    return winners[0]


def run_location_scripts(commands, location, event):
    """Fire-and-forget every command of a location transition.

    Launched detached and windowless like run_wsl_command: a slow or broken
    script must not stall location tracking, and under pythonw there is no
    console for it to write to anyway."""
    CREATE_NO_WINDOW = 0x08000000
    for command in commands or []:
        try:
            subprocess.Popen(
                command, shell=True,
                creationflags=CREATE_NO_WINDOW,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
            )
            print(f"Location {event} [{location}]: launched {command}")
        except Exception as e:
            print(f"Location {event} [{location}]: failed to launch {command}: {e}")


def apply_location(detected, force=False):
    """Adopt `detected` as the current location, running transition scripts.

    A None detection (only the laptop panel, or an ambiguous tie) is not a
    location change — it leaves everything as it is, which is what makes
    undocking keep the last known location.

    `force` re-runs the entry scripts even when the location has not changed;
    startup uses it so every daemon launch re-applies its location."""
    global CURRENT_LOCATION

    if detected is None:
        return
    if detected == CURRENT_LOCATION and not force:
        return

    previous = CURRENT_LOCATION
    CURRENT_LOCATION = detected
    persist_location(detected)
    print(f"Location: {previous or 'unknown'} -> {detected}")

    ## Only leave a location we are actually leaving: a forced re-entry into
    ## the same place must not run its own on_exit first.
    if previous and previous != detected:
        run_location_scripts(LOCATIONS.get(previous, {}).get("on_exit"), previous, "on_exit")
    run_location_scripts(LOCATIONS.get(detected, {}).get("on_enter"), detected, "on_enter")


def initialize_location():
    """Resolve the location once, synchronously, before the workers start.

    Startup always counts as a location change: the entry scripts run on every
    launch, even when we come back up in the same place. That makes them the
    place to put anything that must hold for the session (mounts, VPN, docker,
    peripherals), since a daemon restart re-establishes it rather than assuming
    a previous run left it in place.

    With no location monitor attached we fall back to what the previous run
    persisted, so booting with the lid alone still enters the last known
    location instead of entering nothing."""
    global CURRENT_LOCATION

    CURRENT_LOCATION = load_persisted_location()
    if CURRENT_LOCATION:
        print(f"Location: restored '{CURRENT_LOCATION}' from {LOCATION_FILE}")

    detected = detect_location()
    if detected is None:
        detected = CURRENT_LOCATION
        if detected is None:
            print("Location: no location monitor attached and none persisted — nothing to enter")
            return
        print(f"Location: no location monitor attached, re-entering '{detected}'")

    apply_location(detected, force=True)


def monitor_location():
    """Polls for monitor changes and applies location transitions; a display
    change seen by monitor_displays wakes it at once."""
    print("Starting location monitor")
    wake = DISPLAY_WAKE["location"]
    while True:
        wake.wait(LOCATION_POLL_SECONDS)
        wake.clear()
        try:
            apply_location(detect_location())
        except Exception as e:
            print(f"Location monitor error: {e}")
            traceback.print_exc()


## --- Theme by monitors -------------------------------------------------------
## The attached monitors give a display status: a location's name (home,
## office) when its monitors are attached, `other` when only undeclared
## external screens are (a beamer, a TV), `solo` with the laptop panel alone.
## zones.json -> theme.statuses maps each status to the OS theme, applied on
## every status change, even when the theme is the same (home -> solo re-applies
## dark), so a manual switch sticks only until the status changes. The first
## reading after the daemon starts counts as a change.
THEMES_KEY = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"


def set_os_theme(light):
    """Switch apps and system (taskbar, Start) to light or dark mode and tell
    every top-level window, so Explorer and apps repaint without a sign-out."""
    value = 1 if light else 0
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, THEMES_KEY) as key:
        winreg.SetValueEx(key, "AppsUseLightTheme", 0, winreg.REG_DWORD, value)
        winreg.SetValueEx(key, "SystemUsesLightTheme", 0, winreg.REG_DWORD, value)
    win32gui.SendMessageTimeout(
        win32con.HWND_BROADCAST, win32con.WM_SETTINGCHANGE, 0, "ImmersiveColorSet",
        win32con.SMTO_ABORTIFHUNG, 5000,
    )


def apply_theme_command(spec):
    """MSG:THEME:<light|dark|toggle> from the macropad. Like a manual switch,
    it holds until the display status next changes."""
    if spec == "toggle":
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, THEMES_KEY) as key:
                light = not winreg.QueryValueEx(key, "AppsUseLightTheme")[0]
        except FileNotFoundError:
            light = False  ## no value yet means Windows is in light mode
    elif spec in ("light", "dark"):
        light = spec == "light"
    else:
        print(f"Invalid THEME spec '{spec}'")
        return
    set_os_theme(light)
    print(f"Theme: macropad -> {'light' if light else 'dark'} mode")


def display_status():
    """home/office (via detect_location), `other` or `solo`; None when monitors
    of two locations tie, so the caller keeps the current status. Same `_N`
    normalization as detect_location: the suffix only tells two heads of one
    model apart."""
    known = {hw_id.split('_')[0]
             for location in LOCATIONS.values()
             for hw_id in location.get("monitors", {})}
    laptop = {hw_id.split('_')[0] for hw_id in LAPTOP_MONITORS}
    attached = {dev_id for dev_id, _ in active_monitors()}
    if attached & known:
        return detect_location()
    if attached - laptop:
        return "other"
    return "solo"


def monitor_theme():
    """Polls the display status and applies its theme on every change."""
    poll = THEME_CONFIG.get("poll", 10)
    statuses = THEME_CONFIG.get("statuses", {})
    print(f"Starting theme monitor {statuses}")
    previous = None
    while True:
        try:
            status = display_status()
            if status is not None and status != previous:
                theme = statuses.get(status)
                if theme in ("light", "dark"):
                    set_os_theme(theme == "light")
                print(f"Theme: {previous or 'startup'} -> {status}, {theme or 'no'} theme")
                previous = status
        except Exception as e:
            print(f"Theme monitor error: {e}")
            traceback.print_exc()
        DISPLAY_WAKE["theme"].wait(poll)
        DISPLAY_WAKE["theme"].clear()


## --- Display changes ---------------------------------------------------------
## Docking, undocking or a USB hub coming and going changes the monitor set.
## Window moves already read the monitors live; what has to follow the change
## is everything that caches or polls them: the Teams/OBS zone corners, the
## location, the theme, and the macropad layout when the macropad hangs off the
## same hub. Windows broadcasts WM_DISPLAYCHANGE to top-level windows, so a
## hidden one catches the change at once; a slow poll of the monitor set backs
## it up for changes that arrive without the broadcast.
DISPLAY_POLL_SECONDS = 3
DISPLAY_SETTLE_SECONDS = 2       ## Windows reports intermediate layouts while it re-plans
DISPLAY_SETTLE_MAX_SECONDS = 15
WM_DISPLAYCHANGE = 0x007E
DISPLAY_WAKE = {name: threading.Event() for name in ("location", "theme")}
_display_changed = threading.Event()


def monitor_signature():
    """The attached monitors and their work areas, comparable across reads."""
    return tuple(sorted(active_monitors()))


def describe_monitors(signature):
    return ", ".join(f"{dev_id}{list(rect)}" for dev_id, rect in signature) or "none"


def display_message_window():
    """Hidden top-level window whose only job is to hear WM_DISPLAYCHANGE.
    Not a message-only window: those do not receive broadcasts."""
    def wndproc(hwnd, msg, wparam, lparam):
        if msg == WM_DISPLAYCHANGE:
            _display_changed.set()
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    try:
        wc = win32gui.WNDCLASS()
        wc.lpfnWndProc = wndproc
        wc.lpszClassName = "MacropadDisplayWatcher"
        wc.hInstance = win32api.GetModuleHandle(None)
        class_atom = win32gui.RegisterClass(wc)
        win32gui.CreateWindow(class_atom, "MacropadDisplayWatcher", 0, 0, 0, 0, 0,
                              0, 0, wc.hInstance, None)
        win32gui.PumpMessages()
    except Exception as e:
        ## The poll in monitor_displays still catches every change, only later.
        print(f"Display message window died, relying on polling: {e}")
        traceback.print_exc()


def on_display_change(old, new, source):
    print(f"Displays changed ({source}): {describe_monitors(old)} -> {describe_monitors(new)}")
    refresh_teams_zone_corners()
    for wake in DISPLAY_WAKE.values():
        wake.set()
    resend_macropad_config("display change")


def monitor_displays():
    print("Starting display monitor")
    current = monitor_signature()
    while True:
        _display_changed.wait(DISPLAY_POLL_SECONDS)
        source = "WM_DISPLAYCHANGE" if _display_changed.is_set() else "poll"
        _display_changed.clear()
        try:
            seen = monitor_signature()
            if seen == current:
                continue
            ## Act on the layout Windows settles on, not on the half-built
            ## ones it reports while monitors are still being added or removed.
            deadline = time.monotonic() + DISPLAY_SETTLE_MAX_SECONDS
            while time.monotonic() < deadline:
                time.sleep(DISPLAY_SETTLE_SECONDS)
                _display_changed.clear()
                again = monitor_signature()
                if again == seen:
                    break
                seen = again
            on_display_change(current, seen, source)
            current = seen
        except Exception as e:
            print(f"Display monitor error: {e}")
            traceback.print_exc()


## --- Anti-idle -------------------------------------------------------------
## Domain policy locks the session after a fixed idle period and the timeout is
## not ours to change. A location in zones.json may declare a longer
## `inactivity_budget`: while that location is the active one we
## keep the session alive by synthesizing a phantom keypress before the system
## counter expires, and we STOP doing it once the human has been away for
## (budget - system limit) — so the session still locks, just at `budget`
## instead of at the policy value. A location without `inactivity_budget` keeps
## the system limit, and the loop never injects anything.
DEFAULT_INACTIVITY_LIMIT = 300    ## fallback when the registry says nothing
VK_NONAME = 0xFC                  ## reserved virtual key with no meaning
KEYEVENTF_KEYUP = 0x0002
INACTIVITY_TICK_SECONDS = 5
## Ceiling relative to the system limit, so a policy change scales the cadence
## on its own. In practice the absolute cap below is the binding constraint.
INACTIVITY_INJECT_AT = 0.6
## Hard cap on the gap between injections, regardless of the fraction above.
## This is what actually governs the cadence: the 0.6 fraction alone (180 s
## against a 300 s limit) did NOT keep the session alive in testing even though
## the injections were provably registering in GetLastInputInfo. 10 s did. If
## the session ever locks again, lower this before suspecting anything else.
INACTIVITY_MAX_INTERVAL_SECONDS = 120


def read_system_inactivity_limit():
    """Seconds of inactivity after which policy locks the session.

    Two independent mechanisms can do it and both read the same idle counter:
    the secure screensaver (`ScreenSaveTimeOut`, but only when it is both
    active AND secure) and Winlogon's machine inactivity limit
    (`InactivityTimeoutSecs`). Whichever fires first is the real deadline, so
    take the minimum. Read at runtime rather than hardcoded because the GPO
    owns these values and can change them under us."""
    limits = []

    ## The Policies branch is what the GPO writes; the plain Control Panel key
    ## is the user's own setting and only matters when no policy applies.
    for path in (r"Software\Policies\Microsoft\Windows\Control Panel\Desktop",
                 r"Control Panel\Desktop"):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                def value(name):
                    try:
                        return str(winreg.QueryValueEx(key, name)[0])
                    except OSError:
                        return None

                timeout = value("ScreenSaveTimeOut")
                if timeout and value("ScreenSaveActive") == "1" and value("ScreenSaverIsSecure") == "1":
                    limits.append(int(timeout))
                    break
        except OSError:
            pass

    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System") as key:
            seconds = int(winreg.QueryValueEx(key, "InactivityTimeoutSecs")[0])
            if seconds > 0:
                limits.append(seconds)
    except OSError:
        pass

    if not limits:
        print(f"Anti-idle: no lock timeout found in registry, assuming {DEFAULT_INACTIVITY_LIMIT}s")
        return DEFAULT_INACTIVITY_LIMIT
    return min(limits)


def inactivity_budget(system_limit):
    """Inactivity budget of the current location.

    A location declares `inactivity_budget` in zones.json; without one, or
    before any location has been resolved, the policy limit stands and the
    anti-idle loop stays inert. Never returns less than the policy limit —
    a shorter budget would mean locking the machine EARLIER than policy asks,
    which is not this feature's business."""
    location = LOCATIONS.get(CURRENT_LOCATION) if CURRENT_LOCATION else None
    if not location:
        return system_limit

    try:
        return max(int(location.get("inactivity_budget", system_limit)), system_limit)
    except (TypeError, ValueError):
        print(f"Anti-idle: invalid inactivity_budget for location '{CURRENT_LOCATION}'")
        return system_limit


def press_phantom_key():
    """Reset the system idle counter with the least intrusive input available.

    VK_NONAME is documented as reserved and carries no meaning, so it produces
    no character and no scancode anything translates — yet the injection still
    updates GetLastInputInfo, which is what both lock mechanisms read.

    Do NOT go back to F13-F24: this used F15 first, on the reasoning that no
    modern PC keyboard has the key. Wrong reasoning — xterm-style terminals,
    Windows Terminal among them, DO map those to ANSI escape sequences, and a
    WSL shell echoed each phantom press as stray characters.

    Emitted via keybd_event rather than the `keyboard` package on purpose: the
    daemon switches keyboard layouts constantly and we want a raw virtual-key
    event, not a layout-translated one."""
    user32 = ctypes.windll.user32
    user32.keybd_event(VK_NONAME, 0, 0, 0)
    user32.keybd_event(VK_NONAME, 0, KEYEVENTF_KEYUP, 0)


class LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.wintypes.UINT),
                ("dwTime", ctypes.wintypes.DWORD)]


def monitor_inactivity():
    """Keeps the session alive up to the monitor-conditioned budget.

    GetLastInputInfo cannot distinguish our injections from real typing, so
    measuring how long the *human* has been away needs the absolute tick of the
    last input: after each injection we record the tick it produced, and any
    later tick that isn't that one is real user activity. Two clocks therefore
    run here — the system's idle time (which our own keypresses reset, and which
    decides WHEN to inject) and the human's idle time (which only real input
    resets, and which decides WHETHER to keep injecting)."""
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    lii = LASTINPUTINFO()
    lii.cbSize = ctypes.sizeof(LASTINPUTINFO)

    def last_input_tick():
        if not user32.GetLastInputInfo(ctypes.byref(lii)):
            return None
        return lii.dwTime

    def seconds_since(tick):
        ## Masking to 32 bits makes this correct across GetTickCount's ~49-day
        ## wrap-around, where a plain subtraction would go negative.
        return ((kernel32.GetTickCount() - tick) & 0xFFFFFFFF) / 1000.0

    system_limit = read_system_inactivity_limit()
    inject_after = system_limit * INACTIVITY_INJECT_AT
    if INACTIVITY_MAX_INTERVAL_SECONDS:
        inject_after = min(inject_after, INACTIVITY_MAX_INTERVAL_SECONDS)
    print(f"Anti-idle: policy locks after {system_limit}s; will inject past {int(inject_after)}s idle")

    human_tick = last_input_tick()
    injected_tick = None
    ## Set when an injection's tick could not be read back yet, so the next new
    ## tick we see is adopted as ours instead of read as the user returning.
    adopt_next_tick = False
    budget = inactivity_budget(system_limit)
    budget_exhausted = False
    print(f"Anti-idle: initial budget {budget}s")

    while True:
        time.sleep(INACTIVITY_TICK_SECONDS)
        try:
            ## A dict lookup on the current location now, not a monitor
            ## enumeration, so re-reading it every tick costs nothing.
            new_budget = inactivity_budget(system_limit)
            if new_budget != budget:
                print(f"Anti-idle: budget {budget}s -> {new_budget}s (location changed)")
                budget = new_budget
                budget_exhausted = False

            tick = last_input_tick()
            if tick is None or human_tick is None:
                human_tick = tick
                continue

            if tick != injected_tick and tick != human_tick:
                if adopt_next_tick:
                    injected_tick = tick
                    adopt_next_tick = False
                else:
                    human_tick = tick
                    if budget_exhausted:
                        print("Anti-idle: user is back, budget re-armed")
                        budget_exhausted = False

            ## No extended budget for this monitor set: leave the policy alone.
            if budget <= system_limit:
                continue

            human_idle = seconds_since(human_tick)

            ## Stop `system_limit` short of the budget so the natural lock lands
            ## exactly at `budget` — the whole point of the config value.
            if human_idle >= budget - system_limit:
                if not budget_exhausted:
                    print(f"Anti-idle: human idle {int(human_idle)}s exhausted the {budget}s "
                          f"budget — letting the session lock")
                    budget_exhausted = True
                continue

            if seconds_since(tick) >= inject_after:
                press_phantom_key()
                ## Give the raw input thread a moment to register the event
                ## before reading back the tick it produced.
                time.sleep(0.05)
                new_tick = last_input_tick()
                if new_tick is None or new_tick == tick:
                    adopt_next_tick = True
                else:
                    injected_tick = new_tick
                ## Logging the tick on both sides of the injection is the whole
                ## diagnostic: an unchanged tick means keybd_event did nothing,
                ## a changed one means the system did register our keystroke and
                ## any remaining lock is decided by something other than
                ## GetLastInputInfo.
                debug and print(f"Anti-idle: phantom key sent, tick {tick} -> {new_tick} "
                                f"({'NO CHANGE' if new_tick == tick else 'idle reset'}), "
                                f"human idle {int(human_idle)}s of {budget}s")
        except Exception as e:
            print(f"Anti-idle error: {e}")
            traceback.print_exc()


def cycle_window_zone(direction):
    global WINDOW_ZONE_INDEX, WINDOW_ZONE_LAST_PRESS

    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        return

    now = time.monotonic()
    last_press = WINDOW_ZONE_LAST_PRESS.get(hwnd)
    cur_idx = WINDOW_ZONE_INDEX.get(hwnd)
    if last_press is None or (now - last_press) > ZONE_CYCLE_RESET_SECONDS:
        cur_idx = None

    if cur_idx is None:
        new_idx = 0 if direction > 0 else len(ZONE_CYCLE) - 1
    else:
        new_idx = (cur_idx + direction) % len(ZONE_CYCLE)

    WINDOW_ZONE_INDEX[hwnd] = new_idx
    WINDOW_ZONE_LAST_PRESS[hwnd] = now
    zone_key = ZONE_CYCLE[new_idx]
    print(f"Cycling hwnd {hwnd} to zone[{new_idx}] = {zone_key}")
    move_window_to_zone(zone_key)


def on_zone_cycle_next():
    cycle_window_zone(+1)


def on_zone_cycle_prev():
    cycle_window_zone(-1)


def move_window_to_desktop(direction):
    """Move the foreground window to the virtual desktop on its left (-1) or
    right (+1) and follow it there. Does nothing at the first or last desktop.

    pyvda is imported here, not at the top, so a Windows build it does not
    support only disables this hotkey instead of the whole daemon.
    """
    try:
        from pyvda import AppView, VirtualDesktop, get_virtual_desktops
    except ImportError as e:
        print(f"pyvda unavailable, cannot move window between desktops: {e}")
        return

    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        return

    view = AppView(hwnd)
    current = view.desktop.number
    target = current + direction
    total = len(get_virtual_desktops())
    if target < 1 or target > total:
        print(f"No desktop {'left' if direction < 0 else 'right'} of {current} (of {total})")
        return

    print(f"Moving hwnd {hwnd} from desktop {current} to {target}")
    view.move(VirtualDesktop(target))
    VirtualDesktop(target).go()
    view.set_focus()


def hotkey_listener():
    """Register ctrl+alt+shift+left/right (cycle zones) and ctrl+win+alt+shift+F13/F14
    (move window to the left/right virtual desktop) via WinAPI RegisterHotKey
    and pump messages.

    Using the WinAPI instead of the `keyboard` library avoids installing a
    low-level keyboard hook (which on Windows interferes with the Win key and
    swallows non-matching keystrokes).
    """
    user32 = ctypes.windll.user32

    MOD_ALT = 0x0001
    MOD_CONTROL = 0x0002
    MOD_SHIFT = 0x0004
    MOD_WIN = 0x0008
    MOD_NOREPEAT = 0x4000
    WM_HOTKEY = 0x0312
    VK_LEFT = 0x25
    VK_RIGHT = 0x27
    VK_F13 = 0x7C
    VK_F14 = 0x7D

    HOTKEY_PREV = 1
    HOTKEY_NEXT = 2
    HOTKEY_DESKTOP_LEFT = 3
    HOTKEY_DESKTOP_RIGHT = 4

    mods = MOD_CONTROL | MOD_ALT | MOD_SHIFT | MOD_NOREPEAT
    desktop_mods = mods | MOD_WIN

    if not user32.RegisterHotKey(None, HOTKEY_PREV, mods, VK_LEFT):
        print("Failed to register hotkey ctrl+alt+shift+left")
    if not user32.RegisterHotKey(None, HOTKEY_NEXT, mods, VK_RIGHT):
        print("Failed to register hotkey ctrl+alt+shift+right")
    if not user32.RegisterHotKey(None, HOTKEY_DESKTOP_LEFT, desktop_mods, VK_F13):
        print("Failed to register hotkey ctrl+win+alt+shift+F13")
    if not user32.RegisterHotKey(None, HOTKEY_DESKTOP_RIGHT, desktop_mods, VK_F14):
        print("Failed to register hotkey ctrl+win+alt+shift+F14")

    msg = ctypes.wintypes.MSG()
    while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
        if msg.message == WM_HOTKEY:
            try:
                if msg.wParam == HOTKEY_PREV:
                    on_zone_cycle_prev()
                elif msg.wParam == HOTKEY_NEXT:
                    on_zone_cycle_next()
                elif msg.wParam == HOTKEY_DESKTOP_LEFT:
                    move_window_to_desktop(-1)
                elif msg.wParam == HOTKEY_DESKTOP_RIGHT:
                    move_window_to_desktop(+1)
            except Exception as e:
                print(f"Error handling hotkey {msg.wParam}: {e}")
                traceback.print_exc()
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))


def monitor_keyboard_layout():
    """Polls the foreground window's keyboard layout every 250 ms and
    persists changes for the current program.

    Known limitation: doesn't reliably catch in-place layout changes inside
    Electron / WebView2 hosts (Teams, the new Outlook, ...) because their
    actual keyboard input is dispatched in a renderer subprocess and the
    foreground (host) thread's HKL doesn't consistently reflect what the
    user just selected. Tried TSF (ITfInputProcessorProfiles::GetCurrent
    Language) — turns out that interface reports *this* process's TSF
    state, not the system's, so it doesn't help for cross-process layout
    detection. For Teams, the previously saved layout is still applied
    on focus change via setup_program_layout; only Win+Space switches
    made while staying inside the app are not auto-detected.

    Race-safe: only persists a change when the foreground HWND hasn't moved
    since the previous tick. A different HWND means the layout difference
    is just the new window's input language, not a user-triggered switch,
    so we resync silently and leave APP_LAYOUTS untouched."""
    user32 = ctypes.windll.user32

    last_layout = None
    last_hwnd = None
    last_program = None
    while True:
        time.sleep(0.25)
        try:
            fg_hwnd = user32.GetForegroundWindow()
            if not fg_hwnd:
                continue
            fg_thread = user32.GetWindowThreadProcessId(fg_hwnd, None)
            if not fg_thread:
                continue
            layout = user32.GetKeyboardLayout(fg_thread) & 0xFFFFFFFF
            prog = current_program

            if last_hwnd is None:
                last_layout = layout
                last_hwnd = fg_hwnd
                last_program = prog
                continue

            if fg_hwnd != last_hwnd:
                last_layout = layout
                last_hwnd = fg_hwnd
                last_program = prog
                continue

            ## A program switch (even within the same window, e.g. a VS Code tab
            ## change) means any layout difference we see now is us applying the
            ## new program's layout — or the previous program's layout landing
            ## late — not a user Win+Space. Re-baseline and DON'T persist;
            ## otherwise a fast A->B->A switch saves B's layout under A. We only
            ## learn when both the window AND the program stayed put.
            if prog != last_program:
                last_layout = layout
                last_program = prog
                continue

            if layout == last_layout:
                continue

            prev_name = LAYOUT_MAP.get(last_layout, {}).get('name', f'0x{last_layout:08X}')
            new_name = LAYOUT_MAP.get(layout, {}).get('name', f'0x{layout:08X}')
            print(f"Keyboard layout changed for HWND {fg_hwnd}: {prev_name} -> {new_name}")
            last_layout = layout

            if not prog:
                continue

            ## Programs with a forced layout ignore observed OS changes: the
            ## forced value (e.g. ESP for Teams) re-applies on next focus
            ## event via setup_program_layout, and we don't want stale or
            ## unreliable WebView2-side detection to clobber that.
            if force_layout_for_program(prog) is not None:
                continue

            entry = APP_LAYOUTS.setdefault(prog, {})
            entry['layout'] = layout
            entry['last_used'] = datetime.datetime.now().isoformat()
            try:
                change_tray_icon_layout(layout)
            except Exception as e:
                print(f"Failed to update tray icon: {e}")
        except Exception as e:
            print(f"Layout monitor error: {e}")


# Cargar una imagen para el icono
def store_layouts():
    global APP_LAYOUTS
    if not PERSIST_APP_LAYOUTS:
        return
    while True:
        time.sleep(60)
        try:
            with open(APP_LAYOUTS_FILE, 'w') as file:
                json.dump(APP_LAYOUTS, file, indent=4)
                print (f"App layouts saved to {APP_LAYOUTS_FILE}")
        except Exception as e:
            print (f"Error saving app layouts: {e}")

def launch_program():

    global icon_global

    image = Image.open("default_icon.png")  # Reemplaza con tu icono
    menu = (item('Quit', quit),)
    icon_global = Icon("Macropad", image, menu=menu)

    ## Worker threads. Watchdog is mandatory because supervisor.py uses it to
    ## detect hangs. Heartbeat and winevt listener are pure diagnostics —
    ## only spawned when DIAGNOSTICS_ENABLED is True.
    threads = [
        threading.Thread(target=monitor_macropad, daemon=True, name="macropad"),
        threading.Thread(target=monitor_windows, daemon=True, name="winhook"),
        threading.Thread(target=monitor_keyboard_layout, daemon=True, name="kblayout"),
        threading.Thread(target=check_teams_window, daemon=True, name="teams"),
        threading.Thread(target=store_layouts, daemon=True, name="store_layouts"),
        threading.Thread(target=hotkey_listener, daemon=True, name="hotkeys"),
        threading.Thread(target=monitor_power_state, daemon=True, name="power"),
        threading.Thread(target=monitor_location, daemon=True, name="location"),
        threading.Thread(target=monitor_inactivity, daemon=True, name="antiidle"),
        threading.Thread(target=watchdog, daemon=True, name="watchdog"),
        threading.Thread(target=display_message_window, daemon=True, name="displaymsg"),
        threading.Thread(target=monitor_displays, daemon=True, name="displays"),
    ]
    if THEME_CONFIG:
        threads.append(threading.Thread(target=monitor_theme, daemon=True, name="theme"))
    if DIAGNOSTICS_ENABLED:
        threads.append(threading.Thread(target=heartbeat, daemon=True, name="heartbeat"))
        threads.append(threading.Thread(target=system_event_listener, daemon=True, name="winevt"))

    for t in threads:
        t.start()


    # Initialize system tray icon
    try:
        icon_global.run()
        print("[main] icon_global.run() returned cleanly — main thread will exit")
    except Exception as e:
        print(f"[main] icon_global.run() raised: {e}")
        traceback.print_exc()

    ## Only Quit from the tray menu is a clean exit; losing the tray any other
    ## way is a failure the supervisor restarts us from. os._exit, not
    ## sys.exit: interpreter shutdown with worker threads blocked in native
    ## calls can hang, and a hung exit would be read as a hang and restarted.
    code = EXIT_QUIT if QUIT_REQUESTED else EXIT_TRAY_LOST
    print(f"=== macro-daemon exiting with code {code} ({'quit' if QUIT_REQUESTED else 'tray lost'}) ===")
    try:
        _log_fp.flush()
    except Exception:
        pass
    os._exit(code)

def change_tray_icon_layout(layout_id):
    global current_tray_layout, icon_global
    new_icon = LAYOUT_MAP.get(layout_id,{}).get('icon','default_icon.png')
    icon_global.icon = Image.open(new_icon)
    current_tray_layout = layout_id

def kill_other_instances_same_script():
    me = os.getpid()
    ## A double-click starts us through the py launcher (pyw.exe), whose own
    ## command line also names this script. Without sparing our ancestors we
    ## would terminate the launcher and, through its process tree, ourselves.
    lineage = {me} | {p.pid for p in psutil.Process(me).parents()}

    target = os.path.abspath(sys.argv[0]).lower()
    target_script = target.split(os.sep)[-1]

    print (f"Checking for other instances of {target_script}...")
    for p in psutil.process_iter(["pid", "cmdline"]):
        try:

            ## Ignore myself
            pid = p.info["pid"]
            if pid in lineage:
                continue

            ## Get command line
            cmdline = p.info["cmdline"] or []

            if len(cmdline) < 2:
                continue

            if "python" in cmdline[0].lower() and target_script in cmdline[1].lower():
                # Mata árbol (hijos) primero
                for child in p.children(recursive=True):
                    if child.pid in lineage:
                        continue
                    try:
                        child.terminate()
                    except psutil.Error:
                        pass

                try:
                    p.terminate()  # educado
                except psutil.Error:
                    continue

                # Si no muere rápido, kill
                try:
                    p.wait(timeout=2)
                except psutil.TimeoutExpired:
                    try:
                        p.kill()
                    except psutil.Error:
                        pass


        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass

def window_change_callback(hWinEventHook, event, hwnd, idObject, idChild, dwEventThread, dwmsEventTime):
    global current_program, current_program_hwnd
    try:
        ## EVENT_OBJECT_NAMECHANGE fires for *every* UI element in the system —
        ## toolbar items, listbox entries, taskbar buttons. We only care about
        ## actual top-level window events. This filter drops ~95% of callbacks
        ## before we touch psutil/win32 at all.
        if idObject != OBJID_WINDOW or idChild != CHILDID_SELF:
            return

        ## For title changes, ignore background windows; we only react when
        ## the foreground app retitles itself (e.g. Chrome tab switch).
        if event == EVENT_OBJECT_NAMECHANGE:
            if hwnd != win32gui.GetForegroundWindow():
                return
        elif event != EVENT_SYSTEM_FOREGROUND:
            return

        ## Cheap HWND comparison before the expensive psutil lookup. Only
        ## valid for FOREGROUND (NAMECHANGE on the same HWND can still mean
        ## the resolved program changed, e.g. a Chrome retitle).
        if event == EVENT_SYSTEM_FOREGROUND and hwnd == current_program_hwnd:
            return

        active_program = active_program_name()
        if active_program == current_program:
            current_program_hwnd = hwnd
            return

        print(f"Focus -> {active_program} (HWND {hwnd}, event {event:#x})")
        setup_program(active_program, hwnd)
    except Exception as e:
        print(f"Error in window_change_callback: {e}")
        traceback.print_exc()

def monitor_windows():
    global _event_proc, current_program, current_program_hwnd

    ## Initial setup
    current_program_hwnd = win32gui.GetForegroundWindow()
    active_program = active_program_name()
    setup_program(active_program, current_program_hwnd)

    _event_proc = WinEventProcType(window_change_callback)

    # Hook for FOCUS change
    ctypes.windll.user32.SetWinEventHook(
        EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND,
        0, _event_proc, 0, 0, WINEVENT_OUTOFCONTEXT
    )

    ## Hook for name change (to detect title changes)
    ctypes.windll.user32.SetWinEventHook(
        EVENT_OBJECT_NAMECHANGE, EVENT_OBJECT_NAMECHANGE,
        0, _event_proc, 0, 0, WINEVENT_OUTOFCONTEXT
    )


    msg = ctypes.wintypes.MSG()
    while ctypes.windll.user32.GetMessageW(ctypes.byref(msg), 0, 0, 0) != 0:
        ctypes.windll.user32.TranslateMessageW(ctypes.byref(msg))
        ctypes.windll.user32.DispatchMessageW(ctypes.byref(msg))


if __name__ == "__main__":
    ## Kill other instances of this same script
    kill_other_instances_same_script()

    ## Globally initialize serial port. A macropad that is unplugged (or still
    ## re-enumerating after a reset) has no COM port at all, and pyserial
    ## raises rather than returning — which used to kill the daemon outright on
    ## an otherwise recoverable condition. Everything else the daemon does is
    ## independent of the macropad, and monitor_macropad already retries the
    ## open every 2 s, so log it and carry on: the macropad joins in whenever
    ## it comes back.
    try:
        serial_port_initialize()
    except Exception as e:
        print(f"Serial port not available at startup ({e}); will keep retrying")

    ## Inventory of monitors at startup is purely informational — log it only
    ## when debugging because it can be noisy on multi-monitor setups.
    print_monitor_ids()
    load_zones_config()

    ## Resolve the location before any worker starts: the anti-idle loop reads
    ## its budget from it, and a move made while the daemon was down has to
    ## fire its scripts exactly once, here.
    initialize_location()

    ## Create system tray icon and start monitoring
    launch_program()

