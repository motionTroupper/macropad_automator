# 🧠 Smart Contextual Macropad for Framework Laptop

This project implements a context-aware macropad system that changes its behavior depending on the currently active window on a Windows PC.

It combines a CircuitPython-based firmware running on a physical macropad with a Windows daemon that provides real-time dynamic configuration.

---

## 🧩 Project Structure

```
.
├── code.py              # CircuitPython firmware for the macropad
├── default.json         # Default configuration loaded on startup
├── config.json          # Contextual mappings for keys and colors
├── macro-daemon.pyw      # Windows daemon that detects active window and syncs config
├── supervisor.py         # Keeps the daemon running (started by macro-daemon.pyw itself)
```

---

## 🔧 Components

### `code.py`
Firmware running on the macropad:
- Scans a key matrix using analog multiplexing.
- Sends HID keypresses or serial messages depending on key configuration.
- Controls per-key RGB backlighting.
- Dynamically reloads configuration via USB serial (CDC) when received.

### `macro-daemon.pyw`
Python background process on Windows:
- Monitors the active window (title and process).
- Looks up the appropriate key/color configuration in `config.json`.
- Sends the merged configuration to the macropad via serial (the board's CDC data port, auto-detected).
- Interprets special messages (`MSG:TYPE`, `MSG:OPEN`) received from the macropad and executes them.
- Drives OBS over obs-websocket while Teams sits in an OBS zone: launches it, pins the
  virtual camera, records, and closes it again (see `zones.json` -> `obs`).
- Follows monitor changes (docking, a USB hub unplugged) without a restart: on
  `WM_DISPLAYCHANGE`, or a changed monitor set seen by a 3 s poll, it waits for the
  layout to settle, then recomputes the Teams/OBS zones, re-checks location and theme,
  and resends the macropad layout. `MSG:SCREEN` keys always use the current monitors.

### `supervisor.py`
Started with no arguments, `macro-daemon.pyw` is the supervisor: it stops any previous
instance and runs `macro-daemon.pyw --child`, restarting it when it exits with any code
other than 0 (Quit from the tray menu) or hangs (its watchdog file goes 15 s without an
update). After 3 failures within 10 s it gives up and shows a message box. History goes to
`%TEMP%\macropad-automator\macro-supervisor.log`, with the tail of every failed run's
log. The previous run's own log is kept as `macro-daemon.prev.log`.

### `config.json`
JSON file defining context-specific key behavior and LED color:
- Supports multiple application profiles using regex window matching (e.g., `"outlook|mail"`).
- Allows composite key mappings, color layouts, and symbol overrides.
- Falls back to `"."` profile for defaults.

### `default.json`
The base configuration loaded by the macropad at startup if no context is yet known.

---

## ⚙️ Features

- 🔄 Real-time configuration switching based on active window
- ⌨️ HID key support with modifiers, delays, and multi-key sequences
- 🎨 Per-key RGB color customization
- 🧪 UUID key support (generates and re-types a UUID string)
- 🪟 Auto-detection of app/window context using regex titles
- ⌨️ Keyboard layout switching (EN/ES) based on context
- 🌗 OS light/dark mode follows the display status — `home`, `office`, `solo` (laptop
  panel alone) or `other` (a beamer, a TV) — re-applied on every status change
  (see `zones.json` -> `theme.statuses`); the second-row chord `b1-b2-b3-b4` sends
  `MSG:THEME:toggle` to flip it by hand until the next status change
- 🖥️ `Ctrl+Win+Alt+Shift+F13` / `Ctrl+Win+Alt+Shift+F14` move the active window to the virtual
  desktop on the left / right and follow it there (needs `pyvda`; meant for mouse buttons)
- 🎥 OBS lifecycle follows the Teams window: a single OBS instance is started when Teams
  enters an OBS zone and closed when it leaves, with the virtual camera pinned to the
  camera scene while the program scene is what gets recorded

---

## 🖥️ Requirements

- **Hardware**: A CircuitPython-compatible board with HID + CDC support (e.g., Raspberry Pi Pico)
- **OS**: Windows
- **OBS Studio** 28+ (32.2.1 tested) with its websocket server enabled, for the Teams
  camera/recording automation. Port and password are read from OBS's own
  `%APPDATA%\obs-studio\plugin_config\obs-websocket\config.json`.
- **Python packages**:
  ```bash
  pip install pyserial pystray pygetwindow pywin32 psutil keyboard obsws-python pyvda
  ```

---

## 🚀 Usage

1. Flash `code.py` and `default.json` to the macropad.
2. Connect the macropad to your PC (ensure it appears as a serial device).
3. Run `macro-daemon.pyw` on Windows (a Startup-folder shortcut to it starts it at logon);
   it supervises itself, so no other launcher or scheduled task is needed.
4. When you switch applications, the daemon detects the window and sends the corresponding layout to the macropad.
5. Press a key on the macropad to trigger its contextual action.

---

## 📝 Example `keys` mapping

```json
"b1": "\e\e\C\S1\s\c\sgi",
"d1": "c\pp3\n",
"e3": "MSG:TYPE:#UUID#",
"e4": "MSG:TYPE:#NEW_UUID##UUID#"
```

---

## 📄 License
MIT License – Based on original by Daniel Schaefer (2023), modified by Raul Martinez (2025)

