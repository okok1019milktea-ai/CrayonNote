from __future__ import annotations

import base64
import difflib
import json
import math
import os
import random
import sqlite3
import shutil
import struct
import subprocess
import sys
import time
import uuid
import wave
import zlib
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

from PyQt6.QtCore import Qt, QObject, QTimer, QUrl, QRect, QSize, QPointF, QRectF, QByteArray, pyqtSignal, QPropertyAnimation, QEasingCurve
from PyQt6.QtNetwork import QLocalServer, QLocalSocket
from PyQt6.QtGui import (
    QAction, QColor, QFont, QKeySequence, QPainter, QPen, QIcon,
    QPainterPath, QTextCharFormat, QTextCursor, QTextFormat,
    QTextDocument, QTextListFormat, QSyntaxHighlighter,
)
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QSplitter,
    QTabWidget, QPlainTextEdit, QTextEdit, QLabel, QPushButton, QToolButton,
    QLineEdit, QComboBox, QCheckBox, QSlider, QDialog,
    QFormLayout, QFileDialog, QMessageBox, QStatusBar, QFrame, QListWidget,
    QListWidgetItem, QSpinBox, QColorDialog, QFontComboBox,
    QMenu, QInputDialog, QButtonGroup, QGroupBox,
    QGraphicsOpacityEffect, QFontDialog, QScrollArea,
    QTextBrowser, QSystemTrayIcon,
)

try:
    from PyQt6.QtMultimedia import QSoundEffect
    MULTIMEDIA_AVAILABLE = True
except Exception:
    QSoundEffect = None
    MULTIMEDIA_AVAILABLE = False

try:
    from PyQt6.QtPrintSupport import QPrinter, QPrintDialog
    PRINT_AVAILABLE = True
except Exception:
    QPrinter = QPrintDialog = None
    PRINT_AVAILABLE = False

try:
    from docx import Document as DocxDocument
    from docx.shared import Pt as DocxPt
    DOCX_AVAILABLE = True
except Exception:
    DocxDocument = None
    DocxPt = None
    DOCX_AVAILABLE = False

APP_NAME = "CrayonNote"
APP_VERSION = "0.3.8"


def resource_path(relative: str) -> Path:
    """Resolve bundled resources in source and PyInstaller one-file builds."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative


def app_data_dir() -> Path:
    if sys.platform == "win32":
        root = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    else:
        root = Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local" / "share"))
    path = root / "CrayonNote"
    legacy = root / "NotepadUltimate"
    # Preserve the user's existing tabs, settings, and document history on upgrade.
    if not path.exists() and legacy.exists():
        try:
            shutil.copytree(legacy, path)
        except Exception:
            path.mkdir(parents=True, exist_ok=True)
    path.mkdir(parents=True, exist_ok=True)
    return path


DATA_DIR = app_data_dir()
SOUND_DIR = DATA_DIR / "sounds"
SOUND_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "history.sqlite3"
SESSION_PATH = DATA_DIR / "session.json"
SETTINGS_PATH = DATA_DIR / "settings.json"


def read_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def write_json_atomic(path: Path, data) -> None:
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


class Settings:
    DEFAULTS = {
        "theme": "crayon",
        "crayon_style_migrated": True,
        "sound_to_my_keyboard": False,
        "keyboard_sound_style": "creamy",
        "sound_to_my_mouse": False,
        "mouse_sound_pack": "normal",
        "mouse_left_enabled": True,
        "mouse_right_enabled": True,
        "mouse_middle_enabled": True,
        "mouse_side_enabled": True,
        "mouse_wheel_enabled": True,
        "keyboard_repeat_while_held": False,
        "keyboard_repeat_interval_ms": 115,
        "keyboard_repeat_ramp": True,
        "hover_sound": True,
        "click_sound": True,
        "sound_volume": 32,
        "editor_font": "Cascadia Code",
        "editor_size": 12,
        "autosave_session": True,
        "timeline_enabled": True,
        # The user explicitly requested auto-start: enable it by default on Windows.
        "launch_at_startup": sys.platform == "win32",
        "window_geometry": "",
    }

    def __init__(self):
        saved = read_json(SETTINGS_PATH, {})
        self.values = dict(self.DEFAULTS)
        if isinstance(saved, dict):
            self.values.update(saved)
            if "keyboard_sound_style" not in saved and "typing_sound_style" in saved:
                self.values["keyboard_sound_style"] = saved.get("typing_sound_style", "creamy")
            # First launch after the CrayonNote rebrand should adopt the requested sketch theme.
            # Later user-selected themes are preserved normally.
            if not saved.get("crayon_style_migrated", False):
                self.values["theme"] = "crayon"
                self.values["crayon_style_migrated"] = True
                self.save()
        self.values.pop("word_wrap", None)
        # The old in-editor typing sound is replaced by an explicit global keyboard switch.
        self.values.pop("typing_sound", None)
        self.values.pop("typing_sound_style", None)

    def get(self, key, default=None):
        return self.values.get(key, default)

    def set(self, key, value):
        self.values[key] = value
        self.save()

    def save(self):
        write_json_atomic(SETTINGS_PATH, self.values)


def configure_windows_autostart(enabled: bool):
    """Add/remove CrayonNote from the current user's Windows Run registry key.

    This uses HKCU only, so it does not require Administrator privileges.
    The --background argument makes Windows start the app directly in the tray.
    """
    if sys.platform != "win32":
        return False, "Tự khởi động cùng Windows chỉ hỗ trợ trên Windows 10/11."

    try:
        import winreg

        run_key = r"Software\Microsoft\Windows\CurrentVersion\Run"
        value_name = "CrayonNote"
        access = winreg.KEY_SET_VALUE | getattr(winreg, "KEY_WOW64_64KEY", 0)

        if enabled:
            if getattr(sys, "frozen", False):
                command_parts = [str(Path(sys.executable).resolve()), "--background"]
            else:
                python_exe = Path(sys.executable).resolve()
                pythonw_exe = python_exe.with_name("pythonw.exe")
                launcher = pythonw_exe if pythonw_exe.exists() else python_exe
                command_parts = [str(launcher), str(Path(__file__).resolve()), "--background"]
            command = subprocess.list2cmdline(command_parts)
            with winreg.CreateKeyEx(
                winreg.HKEY_CURRENT_USER, run_key, 0, access
            ) as key:
                winreg.SetValueEx(key, value_name, 0, winreg.REG_SZ, command)
            return True, "CrayonNote sẽ tự khởi động cùng Windows và chạy trong khay hệ thống."

        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, run_key, 0, access) as key:
                try:
                    winreg.DeleteValue(key, value_name)
                except FileNotFoundError:
                    pass
        except FileNotFoundError:
            pass
        return True, "Đã tắt tự khởi động cùng Windows."
    except Exception as exc:
        return False, f"Không thể cập nhật mục khởi động Windows: {exc}"


class SoundEngine:
    """Plays user-supplied key-specific sound packs plus separate UI sounds."""
    STYLE_FOLDERS = {
        "creamy": "creams",
        "chocolate": "chocolate",
        "silver": "siliver",  # Preserve the uploaded folder's exact spelling.
    }

    def __init__(self, settings: Settings):
        self.settings = settings
        self.effects: dict[str, list] = {"hover": [], "click": []}
        self.indices = {"hover": 0, "click": 0}
        self.key_map: dict[str, list[str]] = {}
        self.clip_effects: dict[str, list] = {}
        self.clip_indices: dict[str, int] = {}
        self._pressed_keys: set[str] = set()
        self._last_key_play: dict[str, float] = {}
        self._key_down_since: dict[str, float] = {}
        self._key_clip_indices: dict[str, int] = {}
        self.fallback_clip_ids: list[str] = []
        self.mouse_effects: dict[str, list[list]] = {}
        self.mouse_event_indices: dict[str, int] = {}
        self.mouse_variant_indices: dict[tuple[str, int], int] = {}
        self._generate_wavs()
        if MULTIMEDIA_AVAILABLE:
            self._load_effects()

    @staticmethod
    def _write_wav(path: Path, samples, sample_rate=22050):
        with wave.open(str(path), "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(sample_rate)
            packed = b"".join(
                struct.pack("<h", max(-32767, min(32767, int(sample * 32767))))
                for sample in samples
            )
            wf.writeframes(packed)

    def _generate_wavs(self):
        """Only make the two small UI effects; typing uses the supplied sound packs."""
        sr = 22050
        rng = random.Random(291)
        for name, freq, duration, amp in (
            ("hover", 1480, 0.034, 0.18),
            ("click", 610, 0.067, 0.30),
        ):
            count = int(sr * duration)
            samples = []
            for i in range(count):
                t = i / sr
                env = math.exp(-t * (100 if name == "hover" else 56)) * min(1.0, t * 220)
                tone = math.sin(2 * math.pi * freq * t) * (0.65 if name == "hover" else 0.45)
                noise = rng.uniform(-1, 1) * (0.08 if name == "hover" else 0.20)
                samples.append((tone + noise) * env * amp)
            self._write_wav(SOUND_DIR / f"{name}.wav", samples, sr)

    def _make_effect(self, path: Path):
        effect = QSoundEffect()
        effect.setSource(QUrl.fromLocalFile(str(path.resolve())))
        effect.setLoopCount(1)
        effect.setVolume(float(self.settings.get("sound_volume", 32)) / 100.0)
        return effect

    def _load_effects(self):
        loaded = {"hover": [], "click": []}
        try:
            for kind in ("hover", "click"):
                effect = self._make_effect(SOUND_DIR / f"{kind}.wav")
                loaded[kind].append(effect)
            self.effects = loaded
            self.indices = {"hover": 0, "click": 0}
            self._load_keyboard_pack()
            self._load_mouse_pack()
        except Exception:
            self.effects = {"hover": [], "click": []}
            self.clip_effects = {}
            self.key_map = {}
            self.mouse_effects = {}

    def _load_keyboard_pack(self):
        self.key_map = {}
        self.clip_effects = {}
        self.clip_indices = {}
        self._key_clip_indices = {}
        self.fallback_clip_ids = []
        self.reset_pressed_keys()
        if not MULTIMEDIA_AVAILABLE:
            return

        style = str(self.settings.get("keyboard_sound_style", "creamy")).lower()
        if style not in self.STYLE_FOLDERS:
            style = "creamy"
        folder = self.STYLE_FOLDERS[style]
        index_path = resource_path("assets/keyboard_sounds/index.json")
        index_data = read_json(index_path, {})
        style_data = index_data.get("styles", {}).get(style, {})
        key_map = style_data.get("keys", {})
        if not isinstance(key_map, dict) or not key_map:
            return

        self.key_map = {
            str(code): [str(clip_id) for clip_id in clip_ids]
            for code, clip_ids in key_map.items()
            if isinstance(clip_ids, list) and clip_ids
        }
        unique_clip_ids = sorted({clip_id for clips in self.key_map.values() for clip_id in clips})
        clip_dir = resource_path(f"assets/keyboard_sounds/clips/{folder}")
        for clip_id in unique_clip_ids:
            clip_path = clip_dir / f"{clip_id}.wav"
            if not clip_path.is_file():
                continue
            # Two instances per sample allow fast repeated keys without cutting off the previous tap.
            self.clip_effects[clip_id] = [self._make_effect(clip_path), self._make_effect(clip_path)]
            self.clip_indices[clip_id] = 0
        self.fallback_clip_ids = list(self.clip_effects.keys())

    def _load_mouse_pack(self):
        """Load pre-trimmed WAV clips generated from the user's mouse sound packs."""
        self.mouse_effects = {}
        self.mouse_event_indices = {}
        self.mouse_variant_indices = {}
        if not MULTIMEDIA_AVAILABLE:
            return
        index_data = read_json(resource_path("assets/mouse_sounds/index.json"), {})
        packs = index_data.get("packs", {}) if isinstance(index_data, dict) else {}
        pack_id = str(self.settings.get("mouse_sound_pack", "normal"))
        pack = packs.get(pack_id)
        if not pack and packs:
            pack_id = next(iter(packs))
            pack = packs.get(pack_id)
            self.settings.values["mouse_sound_pack"] = pack_id
            self.settings.save()
        if not isinstance(pack, dict):
            return
        clip_root = resource_path("assets/mouse_sounds/clips")
        for event_name, relative_paths in pack.get("events", {}).items():
            pools = []
            for relative in relative_paths if isinstance(relative_paths, list) else []:
                path = (clip_root / str(relative)).resolve()
                if not path.is_file():
                    continue
                try:
                    pools.append([self._make_effect(path), self._make_effect(path)])
                except Exception:
                    continue
            if pools:
                self.mouse_effects[str(event_name)] = pools
                self.mouse_event_indices[str(event_name)] = 0
                for i in range(len(pools)):
                    self.mouse_variant_indices[(str(event_name), i)] = 0

    def set_mouse_style(self, pack_id: str):
        index_data = read_json(resource_path("assets/mouse_sounds/index.json"), {})
        packs = index_data.get("packs", {}) if isinstance(index_data, dict) else {}
        if pack_id not in packs and packs:
            pack_id = next(iter(packs))
        self.settings.values["mouse_sound_pack"] = pack_id
        self.settings.save()
        self._load_mouse_pack()

    def handle_global_mouse(self, event_name: str):
        """Play the mapped mouse event. Only event names are processed; no pointer data is stored."""
        if not self.settings.get("sound_to_my_mouse", False):
            return
        setting_key = {
            "MouseLeft": "mouse_left_enabled",
            "MouseRight": "mouse_right_enabled",
            "MouseMiddle": "mouse_middle_enabled",
            "Mouse4": "mouse_side_enabled",
            "Mouse5": "mouse_side_enabled",
            "Mouse6": "mouse_side_enabled",
            "Mouse7": "mouse_side_enabled",
            "Mouse8": "mouse_side_enabled",
            "MouseWheelUp": "mouse_wheel_enabled",
            "MouseWheelDown": "mouse_wheel_enabled",
        }.get(event_name)
        if setting_key and not self.settings.get(setting_key, True):
            return
        pools = self.mouse_effects.get(event_name)
        if not pools:
            # Prefer the closest available physical control when the selected pack
            # does not define a wheel or auxiliary-button recording.
            if event_name in ("MouseWheelUp", "MouseWheelDown"):
                fallback_names = ("MouseMiddle", "MouseLeft", "MouseRight")
            elif event_name in ("Mouse4", "Mouse5", "Mouse6", "Mouse7", "Mouse8"):
                fallback_names = ("MouseLeft", "MouseRight", "MouseMiddle")
            else:
                fallback_names = ("MouseLeft", "MouseMiddle", "MouseRight")
            for fallback in fallback_names:
                if self.mouse_effects.get(fallback):
                    pools = self.mouse_effects[fallback]
                    break
        if not pools:
            return
        event_index = self.mouse_event_indices.get(event_name, 0)
        pool_index = event_index % len(pools)
        self.mouse_event_indices[event_name] = event_index + 1
        pool = pools[pool_index]
        variant_index = self.mouse_variant_indices.get((event_name, pool_index), 0)
        self.mouse_variant_indices[(event_name, pool_index)] = variant_index + 1
        try:
            pool[variant_index % len(pool)].play()
        except Exception:
            pass

    def set_keyboard_style(self, style: str):
        if style not in self.STYLE_FOLDERS:
            style = "creamy"
        self.settings.values["keyboard_sound_style"] = style
        self.settings.save()
        self._load_keyboard_pack()

    def update_volume(self, value: int):
        volume = max(0, min(100, int(value))) / 100.0
        for group in self.effects.values():
            for effect in group:
                effect.setVolume(volume)
        for group in self.clip_effects.values():
            for effect in group:
                effect.setVolume(volume)
        for event_pools in self.mouse_effects.values():
            for pool in event_pools:
                for effect in pool:
                    effect.setVolume(volume)

    def handle_global_key(self, key_code: str, is_down: bool):
        """Play a local sound for a physical key event; no text or keystrokes are recorded."""
        if not is_down:
            self._pressed_keys.discard(key_code)
            self._key_down_since.pop(key_code, None)
            self._last_key_play.pop(key_code, None)
            return
        if not self.settings.get("sound_to_my_keyboard", False) or not self.clip_effects:
            return
        if key_code in self._pressed_keys:
            # Key-repeat audio is produced by repeat_held_keys, not OS auto-repeat.
            return
        now = time.monotonic()
        self._pressed_keys.add(key_code)
        self._key_down_since[key_code] = now
        self._last_key_play[key_code] = now
        self._play_key_code_now(key_code)

    def repeat_held_keys(self):
        """Optionally repeat sounds for held keys; disabled by default to avoid unwanted noise."""
        if not self.settings.get("sound_to_my_keyboard", False) or not self.clip_effects:
            return
        if not self.settings.get("keyboard_repeat_while_held", False):
            return
        now = time.monotonic()
        target_interval = int(self.settings.get("keyboard_repeat_interval_ms", 115))
        target_interval = max(70, min(220, target_interval))
        for key_code in tuple(self._pressed_keys):
            interval_ms = target_interval
            if self.settings.get("keyboard_repeat_ramp", True):
                held_seconds = max(0.0, now - self._key_down_since.get(key_code, now))
                progress = min(1.0, held_seconds / 2.4)
                gentle_start = min(260, max(target_interval + 80, int(target_interval * 1.85)))
                interval_ms = int(gentle_start - (gentle_start - target_interval) * progress)
            previous = self._last_key_play.get(key_code, now)
            if (now - previous) >= interval_ms / 1000.0:
                self._last_key_play[key_code] = now
                self._play_key_code_now(key_code)

    def _play_key_code_now(self, key_code: str):
        clip_ids = [clip_id for clip_id in self.key_map.get(key_code, []) if clip_id in self.clip_effects]
        if not clip_ids:
            # Every physical key still makes a sound, including extra/media keys
            # not explicitly present in a particular uploaded sound-pack config.
            clip_ids = self.fallback_clip_ids
        if not clip_ids:
            return

        selection_index = self._key_clip_indices.get(key_code, 0)
        clip_id = clip_ids[selection_index % len(clip_ids)]
        self._key_clip_indices[key_code] = selection_index + 1
        pool = self.clip_effects.get(clip_id, [])
        if not pool:
            return
        pool_index = self.clip_indices.get(clip_id, 0)
        self.clip_indices[clip_id] = pool_index + 1
        try:
            pool[pool_index % len(pool)].play()
        except Exception:
            pass

    def reset_pressed_keys(self):
        self._pressed_keys.clear()
        self._last_key_play.clear()
        self._key_down_since.clear()

    def play(self, kind: str):
        enabled_key = {"hover": "hover_sound", "click": "click_sound"}.get(kind)
        if not enabled_key or not self.settings.get(enabled_key, True):
            return
        group = self.effects.get(kind, [])
        if group:
            index = self.indices[kind] % len(group)
            self.indices[kind] += 1
            try:
                group[index].play()
            except Exception:
                pass
        elif sys.platform == "win32":
            try:
                import winsound
                winsound.MessageBeep(winsound.MB_OK if kind == "click" else winsound.MB_ICONASTERISK)
            except Exception:
                pass


class KeyboardSoundBridge(QObject):
    """Qt signal bridge: deliver hook-thread key codes safely to the GUI thread."""
    key_event = pyqtSignal(str, bool)


# VK -> sound-pack key names. Unknown VKs get a fallback sound from the selected pack.
def windows_key_code(vk: int, scan_code: int, flags: int) -> str:
    extended = bool(flags & 0x01)

    if 0x41 <= vk <= 0x5A:
        return f"Key{chr(vk)}"
    if 0x30 <= vk <= 0x39:
        return f"Digit{chr(vk)}"
    if 0x60 <= vk <= 0x69:
        return f"Numpad{vk - 0x60}"
    if 0x70 <= vk <= 0x87:
        return f"F{vk - 0x6F}"

    # Distinguish the physical numeric-keypad keys even when NumLock is off.
    numpad_scans = {
        0x47: "Numpad7", 0x48: "Numpad8", 0x49: "Numpad9",
        0x4B: "Numpad4", 0x4C: "Numpad5", 0x4D: "Numpad6",
        0x4F: "Numpad1", 0x50: "Numpad2", 0x51: "Numpad3",
        0x52: "Numpad0", 0x53: "NumpadDecimal",
    }
    if not extended and scan_code in numpad_scans and vk in (0x21, 0x22, 0x23, 0x24, 0x25, 0x26, 0x27, 0x28, 0x2D, 0x2E, 0x60, 0x61, 0x62, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69):
        return numpad_scans[scan_code]

    if vk == 0x10:
        return "ShiftRight" if scan_code == 0x36 else "ShiftLeft"
    if vk == 0x11:
        return "ControlRight" if extended else "ControlLeft"
    if vk == 0x12:
        return "AltRight" if extended else "AltLeft"

    fixed = {
        0x03: "Break", 0x08: "Backspace", 0x09: "Tab", 0x0C: "Clear",
        0x0D: "NumpadEnter" if extended else "Enter", 0x13: "Pause",
        0x14: "CapsLock", 0x1B: "Escape", 0x20: "Space",
        0x21: "PageUp", 0x22: "PageDown", 0x23: "End", 0x24: "Home",
        0x25: "ArrowLeft", 0x26: "ArrowUp", 0x27: "ArrowRight", 0x28: "ArrowDown",
        0x2A: "Print", 0x2B: "Execute", 0x2C: "PrintScreen",
        0x2D: "Insert", 0x2E: "Delete", 0x2F: "Help",
        0x5B: "MetaLeft", 0x5C: "MetaRight", 0x5D: "ContextMenu",
        0x5F: "Sleep", 0x6A: "NumpadMultiply", 0x6B: "NumpadAdd",
        0x6D: "NumpadSubtract", 0x6E: "NumpadDecimal", 0x6F: "NumpadDivide",
        0x90: "NumLock", 0x91: "ScrollLock",
        0xA6: "BrowserBack", 0xA7: "BrowserForward", 0xA8: "BrowserRefresh",
        0xA9: "BrowserStop", 0xAA: "BrowserSearch", 0xAB: "BrowserFavorites",
        0xAC: "BrowserHome", 0xAD: "VolumeMute", 0xAE: "VolumeDown",
        0xAF: "VolumeUp", 0xB0: "MediaNext", 0xB1: "MediaPrevious",
        0xB2: "MediaStop", 0xB3: "MediaPlayPause", 0xB4: "LaunchMail",
        0xB5: "MediaSelect", 0xB6: "LaunchApp1", 0xB7: "LaunchApp2",
        0xBA: "Semicolon", 0xBB: "Equal", 0xBC: "Comma", 0xBD: "Minus",
        0xBE: "Period", 0xBF: "Slash", 0xC0: "Backquote",
        0xDB: "BracketLeft", 0xDC: "Backslash", 0xDD: "BracketRight",
        0xDE: "Quote", 0xDF: "OEM8", 0xE2: "IntlBackslash",
        0x92: "NumpadEqual", 0xE5: "ProcessKey", 0xE7: "Packet",
    }
    if vk in fixed:
        return fixed[vk]
    return f"VK_{vk:02X}"


class GlobalKeyboardHook:
    """Windows WH_KEYBOARD_LL hook. It forwards only key identifiers, never typed text."""
    WH_KEYBOARD_LL = 13
    WM_KEYDOWN = 0x0100
    WM_KEYUP = 0x0101
    WM_SYSKEYDOWN = 0x0104
    WM_SYSKEYUP = 0x0105
    WM_QUIT = 0x0012
    LLKHF_EXTENDED = 0x01
    LLKHF_LOWER_IL_INJECTED = 0x02
    LLKHF_INJECTED = 0x10

    def __init__(self, bridge: KeyboardSoundBridge):
        self.bridge = bridge
        self._thread = None
        self._thread_id = 0
        self._hook_handle = None
        self._callback = None
        self._ready = None
        self.error = ""

    def start(self) -> bool:
        if sys.platform != "win32":
            self.error = "Sound to My Keyboard hiện hỗ trợ Windows 10/11."
            return False
        if self._thread is not None and self._thread.is_alive():
            return True
        import threading
        self._ready = threading.Event()
        self.error = ""
        self._thread = threading.Thread(target=self._run, name="CrayonNoteKeyboardHook", daemon=True)
        self._thread.start()
        if not self._ready.wait(3.0):
            self.error = "Windows không phản hồi khi cài keyboard hook."
            self.stop()
            return False
        return self._hook_handle is not None

    def _run(self):
        import ctypes
        from ctypes import wintypes

        class KBDLLHOOKSTRUCT(ctypes.Structure):
            _fields_ = [
                ("vkCode", wintypes.DWORD),
                ("scanCode", wintypes.DWORD),
                ("flags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", ctypes.c_size_t),
            ]

        user32 = ctypes.WinDLL("user32", use_last_error=True)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        LRESULT = ctypes.c_ssize_t
        HOOKPROC = ctypes.WINFUNCTYPE(LRESULT, ctypes.c_int, ctypes.c_size_t, ctypes.c_ssize_t)

        user32.SetWindowsHookExW.argtypes = [ctypes.c_int, HOOKPROC, wintypes.HINSTANCE, wintypes.DWORD]
        user32.SetWindowsHookExW.restype = ctypes.c_void_p
        user32.CallNextHookEx.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_size_t, ctypes.c_ssize_t]
        user32.CallNextHookEx.restype = LRESULT
        user32.UnhookWindowsHookEx.argtypes = [ctypes.c_void_p]
        user32.UnhookWindowsHookEx.restype = wintypes.BOOL
        user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
        user32.GetMessageW.restype = ctypes.c_int
        user32.PeekMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT, wintypes.UINT]
        user32.PostThreadMessageW.argtypes = [wintypes.DWORD, wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t]
        user32.TranslateMessage.argtypes = [ctypes.POINTER(wintypes.MSG)]
        user32.DispatchMessageW.argtypes = [ctypes.POINTER(wintypes.MSG)]
        kernel32.GetCurrentThreadId.restype = wintypes.DWORD
        kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
        kernel32.GetModuleHandleW.restype = wintypes.HMODULE

        self._thread_id = int(kernel32.GetCurrentThreadId())
        msg = wintypes.MSG()
        # Create this thread's message queue before installing the low-level hook.
        user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 0)

        def hook_proc(n_code, w_param, l_param):
            if n_code >= 0:
                try:
                    data = ctypes.cast(l_param, ctypes.POINTER(KBDLLHOOKSTRUCT)).contents
                    flags = int(data.flags)
                    if not (flags & (self.LLKHF_INJECTED | self.LLKHF_LOWER_IL_INJECTED)):
                        message = int(w_param)
                        if message in (self.WM_KEYDOWN, self.WM_SYSKEYDOWN, self.WM_KEYUP, self.WM_SYSKEYUP):
                            code = windows_key_code(int(data.vkCode), int(data.scanCode), flags)
                            is_down = message in (self.WM_KEYDOWN, self.WM_SYSKEYDOWN)
                            self.bridge.key_event.emit(code, is_down)
                except Exception:
                    pass
            return user32.CallNextHookEx(self._hook_handle, n_code, w_param, l_param)

        self._callback = HOOKPROC(hook_proc)
        module = kernel32.GetModuleHandleW(None)
        self._hook_handle = user32.SetWindowsHookExW(self.WH_KEYBOARD_LL, self._callback, module, 0)
        if not self._hook_handle:
            self.error = f"Không thể cài keyboard hook (Windows error {ctypes.get_last_error()})."
            self._ready.set()
            return
        self._ready.set()
        try:
            while True:
                result = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if result <= 0:
                    break
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
        finally:
            if self._hook_handle:
                user32.UnhookWindowsHookEx(self._hook_handle)
                self._hook_handle = None
            self._thread_id = 0

    def stop(self):
        if not self._thread or not self._thread.is_alive():
            self._thread = None
            return
        if sys.platform == "win32" and self._thread_id:
            try:
                import ctypes
                ctypes.WinDLL("user32", use_last_error=True).PostThreadMessageW(
                    self._thread_id, self.WM_QUIT, 0, 0
                )
            except Exception:
                pass
        self._thread.join(timeout=2.0)
        if not self._thread.is_alive():
            self._thread = None


class MouseSoundBridge(QObject):
    """Qt signal bridge for global mouse event identifiers."""
    mouse_event = pyqtSignal(str)


class GlobalMouseHook:
    """Windows WH_MOUSE_LL hook. It forwards button/wheel identifiers only."""
    WH_MOUSE_LL = 14
    WM_QUIT = 0x0012
    WM_LBUTTONDOWN = 0x0201
    WM_RBUTTONDOWN = 0x0204
    WM_MBUTTONDOWN = 0x0207
    WM_MOUSEWHEEL = 0x020A
    WM_XBUTTONDOWN = 0x020B
    WM_MOUSEHWHEEL = 0x020E
    LLMHF_INJECTED = 0x01
    LLMHF_LOWER_IL_INJECTED = 0x02

    def __init__(self, bridge: MouseSoundBridge):
        self.bridge = bridge
        self._thread = None
        self._thread_id = 0
        self._hook_handle = None
        self._callback = None
        self._ready = None
        self.error = ""

    def start(self) -> bool:
        if sys.platform != "win32":
            self.error = "Mouse Click Sound hiện hỗ trợ Windows 10/11."
            return False
        if self._thread is not None and self._thread.is_alive():
            return True
        import threading
        self._ready = threading.Event()
        self.error = ""
        self._thread = threading.Thread(target=self._run, name="CrayonNoteMouseHook", daemon=True)
        self._thread.start()
        if not self._ready.wait(3.0):
            self.error = "Windows không phản hồi khi cài mouse hook."
            self.stop()
            return False
        return self._hook_handle is not None

    def _run(self):
        import ctypes
        from ctypes import wintypes

        class POINT(ctypes.Structure):
            _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]

        class MSLLHOOKSTRUCT(ctypes.Structure):
            _fields_ = [
                ("pt", POINT),
                ("mouseData", wintypes.DWORD),
                ("flags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", ctypes.c_size_t),
            ]

        user32 = ctypes.WinDLL("user32", use_last_error=True)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        LRESULT = ctypes.c_ssize_t
        HOOKPROC = ctypes.WINFUNCTYPE(LRESULT, ctypes.c_int, ctypes.c_size_t, ctypes.c_ssize_t)
        user32.SetWindowsHookExW.argtypes = [ctypes.c_int, HOOKPROC, wintypes.HINSTANCE, wintypes.DWORD]
        user32.SetWindowsHookExW.restype = ctypes.c_void_p
        user32.CallNextHookEx.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_size_t, ctypes.c_ssize_t]
        user32.CallNextHookEx.restype = LRESULT
        user32.UnhookWindowsHookEx.argtypes = [ctypes.c_void_p]
        user32.UnhookWindowsHookEx.restype = wintypes.BOOL
        user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
        user32.GetMessageW.restype = ctypes.c_int
        user32.PeekMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT, wintypes.UINT]
        user32.PostThreadMessageW.argtypes = [wintypes.DWORD, wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t]
        user32.TranslateMessage.argtypes = [ctypes.POINTER(wintypes.MSG)]
        user32.DispatchMessageW.argtypes = [ctypes.POINTER(wintypes.MSG)]
        kernel32.GetCurrentThreadId.restype = wintypes.DWORD
        kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
        kernel32.GetModuleHandleW.restype = wintypes.HMODULE

        self._thread_id = int(kernel32.GetCurrentThreadId())
        msg = wintypes.MSG()
        user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 0)

        def hook_proc(n_code, w_param, l_param):
            if n_code >= 0:
                try:
                    data = ctypes.cast(l_param, ctypes.POINTER(MSLLHOOKSTRUCT)).contents
                    flags = int(data.flags)
                    if not (flags & (self.LLMHF_INJECTED | self.LLMHF_LOWER_IL_INJECTED)):
                        message = int(w_param)
                        event_name = None
                        mouse_data = int(data.mouseData)
                        if message == self.WM_LBUTTONDOWN:
                            event_name = "MouseLeft"
                        elif message == self.WM_RBUTTONDOWN:
                            event_name = "MouseRight"
                        elif message == self.WM_MBUTTONDOWN:
                            event_name = "MouseMiddle"
                        elif message == self.WM_XBUTTONDOWN:
                            xbutton = (mouse_data >> 16) & 0xFFFF
                            event_name = "Mouse4" if xbutton == 1 else "Mouse5"
                        elif message == self.WM_MOUSEWHEEL:
                            delta = ctypes.c_short((mouse_data >> 16) & 0xFFFF).value
                            event_name = "MouseWheelUp" if delta > 0 else "MouseWheelDown"
                        elif message == self.WM_MOUSEHWHEEL:
                            delta = ctypes.c_short((mouse_data >> 16) & 0xFFFF).value
                            event_name = "MouseWheelUp" if delta > 0 else "MouseWheelDown"
                        if event_name:
                            self.bridge.mouse_event.emit(event_name)
                except Exception:
                    pass
            return user32.CallNextHookEx(self._hook_handle, n_code, w_param, l_param)

        self._callback = HOOKPROC(hook_proc)
        self._hook_handle = user32.SetWindowsHookExW(self.WH_MOUSE_LL, self._callback, kernel32.GetModuleHandleW(None), 0)
        if not self._hook_handle:
            self.error = f"Không thể cài mouse hook (Windows error {ctypes.get_last_error()})."
            self._ready.set()
            return
        self._ready.set()
        try:
            while True:
                result = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if result <= 0:
                    break
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
        finally:
            if self._hook_handle:
                user32.UnhookWindowsHookEx(self._hook_handle)
                self._hook_handle = None
            self._thread_id = 0

    def stop(self):
        if not self._thread or not self._thread.is_alive():
            self._thread = None
            return
        if sys.platform == "win32" and self._thread_id:
            try:
                import ctypes
                ctypes.WinDLL("user32", use_last_error=True).PostThreadMessageW(self._thread_id, self.WM_QUIT, 0, 0)
            except Exception:
                pass
        self._thread.join(timeout=2.0)
        if not self._thread.is_alive():
            self._thread = None


class SingleInstanceServer(QObject):
    """A local IPC endpoint so launching the EXE opens the existing tray instance."""
    show_requested = pyqtSignal()
    SERVER_NAME = "CrayonNoteStudio_Application_Instance_v2"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.server = QLocalServer(self)
        self.server.newConnection.connect(self._accept_connections)

    def listen(self) -> bool:
        if self.server.listen(self.SERVER_NAME):
            return True
        QLocalServer.removeServer(self.SERVER_NAME)
        return self.server.listen(self.SERVER_NAME)

    def _accept_connections(self):
        while self.server.hasPendingConnections():
            client = self.server.nextPendingConnection()
            if client is None:
                continue
            client.readyRead.connect(lambda c=client: self._read_request(c))
            client.disconnected.connect(client.deleteLater)
            if client.bytesAvailable():
                self._read_request(client)

    def _read_request(self, client):
        try:
            request = bytes(client.readAll()).decode("utf-8", errors="ignore").strip()
            if request == "SHOW":
                self.show_requested.emit()
        finally:
            client.disconnectFromServer()


def notify_existing_instance(show: bool) -> bool:
    socket = QLocalSocket()
    socket.connectToServer(SingleInstanceServer.SERVER_NAME)
    if not socket.waitForConnected(350):
        return False
    if show:
        socket.write(b"SHOW\n")
        socket.waitForBytesWritten(350)
    socket.disconnectFromServer()
    return True



class SoundButton(QPushButton):
    def __init__(self, text="", sound: Optional[SoundEngine] = None, accent=False, parent=None):
        super().__init__(text, parent)
        self.sound = sound
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setProperty("accent", accent)

    def enterEvent(self, event):
        if self.sound:
            self.sound.play("hover")
        super().enterEvent(event)

    def mousePressEvent(self, event):
        if self.sound and event.button() == Qt.MouseButton.LeftButton:
            self.sound.play("click")
        super().mousePressEvent(event)


class SoundToolButton(QToolButton):
    def __init__(self, sound: Optional[SoundEngine] = None, parent=None):
        super().__init__(parent)
        self.sound = sound
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def enterEvent(self, event):
        if self.sound:
            self.sound.play("hover")
        super().enterEvent(event)

    def mousePressEvent(self, event):
        if self.sound and event.button() == Qt.MouseButton.LeftButton:
            self.sound.play("click")
        super().mousePressEvent(event)


class SoundTextEdit(QTextEdit):
    def __init__(self, sound: SoundEngine, parent=None):
        super().__init__(parent)
        self.sound = sound
        self.setAcceptRichText(True)

    def keyPressEvent(self, event):
        super().keyPressEvent(event)


class CodeHighlighter(QSyntaxHighlighter):
    def __init__(self, document: QTextDocument, language="python"):
        super().__init__(document)
        self.language = language
        self.rules = []
        self._build_rules()

    def _fmt(self, color, bold=False, italic=False):
        f = QTextCharFormat()
        f.setForeground(QColor(color))
        if bold:
            f.setFontWeight(QFont.Weight.Bold)
        if italic:
            f.setFontItalic(True)
        return f

    def _build_rules(self):
        if self.language in ("plain", "text"):
            self.rules = []
        elif self.language in ("python", "py"):
            keywords = "and as assert async await break class continue def del elif else except False finally for from global if import in is lambda None nonlocal not or pass raise return True try while with yield self match case"
            self.rules = [
                (r"\b(" + "|".join(keywords.split()) + r")\b", self._fmt("#c792ea", True)),
                (r"#[^\n]*", self._fmt("#6a9955", False, True)),
                (r"\"([^\"\\]|\\.)*\"|'([^'\\]|\\.)*'", self._fmt("#ecc48d")),
                (r"\b[0-9]+(?:\.[0-9]+)?\b", self._fmt("#f78c6c")),
                (r"\b[A-Za-z_][A-Za-z0-9_]*(?=\s*\()", self._fmt("#82aaff")),
            ]
        elif self.language == "json":
            self.rules = [
                (r'"(?:[^"\\]|\\.)*"(?=\s*:)', self._fmt("#82aaff", True)),
                (r'"(?:[^"\\]|\\.)*"', self._fmt("#ecc48d")),
                (r"\b(true|false|null)\b", self._fmt("#c792ea", True)),
                (r"\b-?[0-9]+(?:\.[0-9]+)?\b", self._fmt("#f78c6c")),
            ]
        elif self.language == "html":
            self.rules = [
                (r"<!--.*?-->", self._fmt("#6a9955", False, True)),
                (r"</?[A-Za-z][A-Za-z0-9:-]*", self._fmt("#c792ea", True)),
                (r"[A-Za-z-]+(?=\=)", self._fmt("#82aaff")),
                (r"\"[^\"]*\"|'[^']*'", self._fmt("#ecc48d")),
            ]
        elif self.language == "css":
            self.rules = [
                (r"/\*[\s\S]*?\*/", self._fmt("#6a9955", False, True)),
                (r"(?<=\{|,)\s*[A-Za-z-]+(?=\s*:)", self._fmt("#82aaff", True)),
                (r"#[0-9A-Fa-f]{3,8}\b", self._fmt("#ecc48d")),
                (r"\b\d+(?:px|em|rem|%|vh|vw)?\b", self._fmt("#f78c6c")),
                (r"[.#][A-Za-z_-][A-Za-z0-9_-]*", self._fmt("#c792ea")),
            ]
        else:
            self.rules = [
                (r"//[^\n]*|#[^\n]*", self._fmt("#6a9955", False, True)),
                (r"\"[^\"]*\"|'[^']*'", self._fmt("#ecc48d")),
                (r"\b(function|const|let|var|return|if|else|class|new|import|from|export|async|await|true|false|null|undefined)\b", self._fmt("#c792ea", True)),
                (r"\b[0-9]+(?:\.[0-9]+)?\b", self._fmt("#f78c6c")),
            ]

    def highlightBlock(self, text):
        import re
        for pattern, fmt in self.rules:
            for match in re.finditer(pattern, text):
                self.setFormat(match.start(), match.end() - match.start(), fmt)


class LineNumberArea(QWidget):
    def __init__(self, editor):
        super().__init__(editor)
        self.editor = editor

    def sizeHint(self):
        return QSize(self.editor.line_number_area_width(), 0)

    def paintEvent(self, event):
        self.editor.line_number_area_paint_event(event)


class CodeEditor(QPlainTextEdit):
    def __init__(self, sound: SoundEngine, language="python", parent=None):
        super().__init__(parent)
        self.sound = sound
        self.line_number_area = LineNumberArea(self)
        self.blockCountChanged.connect(self.update_line_number_area_width)
        self.updateRequest.connect(self.update_line_number_area)
        self.update_line_number_area_width(0)
        self.highlighter = CodeHighlighter(self.document(), language)
        self.setTabStopDistance(self.fontMetrics().horizontalAdvance(" ") * 4)
        self._gutter_background = QColor("#fffefa")
        self._gutter_foreground = QColor("#91a0a5")
        # Deliberately do not highlight the current line: it looked like a black selection band.
        self.setExtraSelections([])

    def keyPressEvent(self, event):
        super().keyPressEvent(event)

    def set_gutter_colors(self, background: str, foreground: str):
        self._gutter_background = QColor(background)
        self._gutter_foreground = QColor(foreground)
        self.line_number_area.update()

    def line_number_area_width(self):
        digits = max(2, len(str(max(1, self.blockCount()))))
        return 18 + self.fontMetrics().horizontalAdvance("9") * digits

    def update_line_number_area_width(self, _):
        self.setViewportMargins(self.line_number_area_width(), 0, 0, 0)

    def update_line_number_area(self, rect, dy):
        if dy:
            self.line_number_area.scroll(0, dy)
        else:
            self.line_number_area.update(0, rect.y(), self.line_number_area.width(), rect.height())
        if rect.contains(self.viewport().rect()):
            self.update_line_number_area_width(0)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        cr = self.contentsRect()
        self.line_number_area.setGeometry(QRect(cr.left(), cr.top(), self.line_number_area_width(), cr.height()))

    def line_number_area_paint_event(self, event):
        painter = QPainter(self.line_number_area)
        painter.fillRect(event.rect(), self._gutter_background)
        block = self.firstVisibleBlock()
        block_number = block.blockNumber()
        top = int(self.blockBoundingGeometry(block).translated(self.contentOffset()).top())
        bottom = top + int(self.blockBoundingRect(block).height())
        while block.isValid() and top <= event.rect().bottom():
            if block.isVisible() and bottom >= event.rect().top():
                painter.setPen(self._gutter_foreground)
                painter.drawText(0, top, self.line_number_area.width() - 7, self.fontMetrics().height(), Qt.AlignmentFlag.AlignRight, str(block_number + 1))
            block = block.next()
            top = bottom
            bottom = top + int(self.blockBoundingRect(block).height())
            block_number += 1

class DocumentTab(QWidget):
    changed = pyqtSignal()

    def __init__(self, sound: SoundEngine, mode="write", title="Untitled", parent=None):
        super().__init__(parent)
        self.sound = sound
        self.mode = mode
        self.document_id = str(uuid.uuid4())
        self.file_path: Optional[str] = None
        self.encoding = "utf-8"
        self.line_ending = "LF"
        self.title = title
        self.code_enabled = True
        self.code_language = "python"
        self.last_saved_content = ""
        self._restoring = False
        self.snapshot_timer = QTimer(self)
        self.snapshot_timer.setSingleShot(True)
        self.snapshot_timer.setInterval(1150)
        self.snapshot_timer.timeout.connect(self.changed.emit)

        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(0, 0, 0, 0)
        self.layout.setSpacing(0)
        if mode == "write":
            self.editor = SoundTextEdit(sound)
            self.editor.setPlaceholderText("Bắt đầu viết điều gì đó thật tuyệt...")
            self.editor.document().contentsChanged.connect(self._on_content_changed)
        else:
            self.editor = CodeEditor(sound, self.code_language)
            self.editor.setPlaceholderText("# Bắt đầu viết code tại đây...")
            self.editor.document().contentsChanged.connect(self._on_content_changed)
        self.layout.addWidget(self.editor)
        self.editor.cursorPositionChanged.connect(self.changed.emit) if hasattr(self.editor, "cursorPositionChanged") else None
        self.editor.document().modificationChanged.connect(self.changed.emit)

    def _on_content_changed(self):
        if not self._restoring:
            self.snapshot_timer.start()
        self.changed.emit()

    def is_modified(self):
        return self.editor.document().isModified()

    def plain_text(self):
        return self.editor.toPlainText()

    def stored_content(self):
        if self.mode == "write":
            return self.editor.toHtml()
        return self.editor.toPlainText()

    def load_content(self, content, kind=None, modified=False):
        self._restoring = True
        try:
            if self.mode == "write":
                if kind == "html":
                    self.editor.setHtml(content)
                else:
                    self.editor.setPlainText(content)
            else:
                self.editor.setPlainText(content)
            self.editor.document().setModified(modified)
        finally:
            self._restoring = False

    def set_mode(self, mode):
        if mode == self.mode:
            return
        plain = self.plain_text()
        self.snapshot_timer.stop()
        self.layout.removeWidget(self.editor)
        self.editor.deleteLater()
        self.mode = mode
        if mode == "write":
            self.editor = SoundTextEdit(self.sound)
            self.editor.setPlainText(plain)
        else:
            self.editor = CodeEditor(self.sound, self.code_language if self.code_enabled else "plain")
            self.editor.setPlainText(plain)
        self.editor.document().contentsChanged.connect(self._on_content_changed)
        self.editor.document().modificationChanged.connect(self.changed.emit)
        self.layout.addWidget(self.editor)
        self.editor.document().setModified(True)
        self.changed.emit()

    def serialize(self):
        return {
            "document_id": self.document_id,
            "mode": self.mode,
            "title": self.title,
            "file_path": self.file_path,
            "encoding": self.encoding,
            "line_ending": self.line_ending,
            "code_enabled": self.code_enabled,
            "code_language": self.code_language,
            "content": self.stored_content(),
            "content_kind": "html" if self.mode == "write" else "text",
            "modified": self.is_modified(),
            "cursor": self.editor.textCursor().position(),
            "scroll": self.editor.verticalScrollBar().value(),
        }


class HistoryStore:
    def __init__(self, path: Path):
        self.path = path
        self._init_db()

    def _connect(self):
        con = sqlite3.connect(self.path, timeout=10)
        con.execute("PRAGMA journal_mode=WAL")
        con.execute("PRAGMA synchronous=NORMAL")
        return con

    def _init_db(self):
        with self._connect() as con:
            con.execute("""CREATE TABLE IF NOT EXISTS snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                document_id TEXT NOT NULL,
                created_at TEXT NOT NULL,
                reason TEXT NOT NULL,
                content BLOB NOT NULL,
                plain_text TEXT NOT NULL,
                char_count INTEGER NOT NULL,
                added_count INTEGER NOT NULL DEFAULT 0,
                deleted_count INTEGER NOT NULL DEFAULT 0
            )""")
            con.execute("CREATE INDEX IF NOT EXISTS idx_snapshots_doc ON snapshots(document_id, id)")

    def add(self, document_id: str, content: str, plain: str, reason="Auto save"):
        with self._connect() as con:
            row = con.execute("SELECT plain_text, content FROM snapshots WHERE document_id=? ORDER BY id DESC LIMIT 1", (document_id,)).fetchone()
            if row and row[0] == plain and zlib.decompress(row[1]).decode("utf-8") == content:
                return None
            previous = row[0] if row else ""
            matcher = difflib.SequenceMatcher(a=previous, b=plain, autojunk=False)
            added = deleted = 0
            for tag, i1, i2, j1, j2 in matcher.get_opcodes():
                if tag in ("insert", "replace"):
                    added += j2 - j1
                if tag in ("delete", "replace"):
                    deleted += i2 - i1
            packed = zlib.compress(content.encode("utf-8"), 6)
            cur = con.execute(
                "INSERT INTO snapshots(document_id,created_at,reason,content,plain_text,char_count,added_count,deleted_count) VALUES(?,?,?,?,?,?,?,?)",
                (document_id, datetime.now().isoformat(timespec="seconds"), reason, packed, plain, len(plain), added, deleted),
            )
            return cur.lastrowid

    def list(self, document_id: str):
        with self._connect() as con:
            return con.execute("SELECT id,created_at,reason,char_count,added_count,deleted_count,content,plain_text FROM snapshots WHERE document_id=? ORDER BY id", (document_id,)).fetchall()

    def get_latest(self, document_id: str):
        rows = self.list(document_id)
        return rows[-1] if rows else None

    def delete_document(self, document_id: str):
        with self._connect() as con:
            con.execute("DELETE FROM snapshots WHERE document_id=?", (document_id,))


class TimelineDialog(QDialog):
    def __init__(self, doc: DocumentTab, store: HistoryStore, sound: SoundEngine, parent=None):
        super().__init__(parent)
        self.doc = doc
        self.store = store
        self.sound = sound
        self.rows = store.list(doc.document_id)
        self.setWindowTitle("Dòng thời gian · Lịch sử tài liệu")
        self.setWindowIcon(QIcon(str(resource_path("assets/time_travel_icon.png"))))
        self.resize(970, 650)
        self.setModal(True)
        root = QVBoxLayout(self)
        title = QLabel("DÒNG THỜI GIAN")
        title.setObjectName("sectionTitle")
        subtitle = QLabel("Xem lại từng mốc, so sánh thay đổi và khôi phục phiên bản cũ.")
        subtitle.setObjectName("muted")
        root.addWidget(title)
        root.addWidget(subtitle)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        self.list = QListWidget()
        self.preview = QTextEdit()
        self.preview.setReadOnly(True)
        self.preview.setPlaceholderText("Chọn một mốc lịch sử để xem trước")
        self.preview.setFont(QFont("Cascadia Code", 10))
        splitter.addWidget(self.list)
        splitter.addWidget(self.preview)
        splitter.setStretchFactor(1, 1)
        root.addWidget(splitter, 1)
        self.info = QLabel("Chưa chọn mốc")
        self.info.setObjectName("muted")
        root.addWidget(self.info)
        timeline_row = QHBoxLayout()
        timeline_row.addWidget(QLabel("QUÁ KHỨ"))
        self.slider = QSlider(Qt.Orientation.Horizontal)
        self.slider.setRange(0, max(0, len(self.rows) - 1))
        self.slider.setSingleStep(1)
        self.slider.setPageStep(1)
        timeline_row.addWidget(self.slider, 1)
        timeline_row.addWidget(QLabel("HIỆN TẠI"))
        root.addLayout(timeline_row)
        controls = QHBoxLayout()
        self.play_btn = SoundButton("▶  Phát lịch sử", sound)
        self.speed = QComboBox()
        self.speed.addItems(["0.5×", "1×", "2×", "4×", "8×"])
        self.speed.setCurrentText("1×")
        self.compare_btn = SoundButton("So sánh với hiện tại", sound)
        self.restore_btn = SoundButton("Khôi phục mốc này", sound, accent=True)
        self.close_btn = SoundButton("Đóng", sound)
        controls.addWidget(self.play_btn)
        controls.addWidget(QLabel("Tốc độ"))
        controls.addWidget(self.speed)
        controls.addStretch(1)
        controls.addWidget(self.compare_btn)
        controls.addWidget(self.restore_btn)
        controls.addWidget(self.close_btn)
        root.addLayout(controls)
        for row in self.rows:
            sid, stamp, reason, count, added, deleted, _blob, _plain = row
            try:
                display_time = datetime.fromisoformat(stamp).strftime("%H:%M:%S  ·  %d/%m/%Y")
            except Exception:
                display_time = stamp
            item = QListWidgetItem(f"●  {display_time}\n    {reason}  ·  {count:,} ký tự  (+{added} / −{deleted})")
            item.setData(Qt.ItemDataRole.UserRole, sid)
            self.list.addItem(item)
        self.list.currentItemChanged.connect(self._select)
        self.slider.valueChanged.connect(self._slider_changed)
        self.compare_btn.clicked.connect(self._compare)
        self.restore_btn.clicked.connect(self._restore)
        self.close_btn.clicked.connect(self.accept)
        self.play_btn.clicked.connect(self._toggle_play)
        self.play_timer = QTimer(self)
        self.play_timer.timeout.connect(self._play_next)
        self.selected_row = None
        if self.list.count():
            self.list.setCurrentRow(self.list.count() - 1)
        else:
            self.restore_btn.setEnabled(False)
            self.compare_btn.setEnabled(False)
            self.play_btn.setEnabled(False)
            self.slider.setEnabled(False)

    def _row_for_item(self, item):
        if not item:
            return None
        sid = item.data(Qt.ItemDataRole.UserRole)
        return next((r for r in self.rows if r[0] == sid), None)

    def _select(self, item, _previous):
        row = self._row_for_item(item)
        self.selected_row = row
        if not row:
            return
        index = self.list.currentRow()
        self.slider.blockSignals(True)
        self.slider.setValue(max(0, index))
        self.slider.blockSignals(False)
        self.preview.setPlainText(row[7])
        self.info.setText(f"Snapshot #{row[0]}  ·  {row[1]}  ·  {row[3]:,} ký tự  ·  +{row[4]} / −{row[5]}")

    def _slider_changed(self, value):
        if 0 <= value < self.list.count() and self.list.currentRow() != value:
            self.list.setCurrentRow(value)

    def _toggle_play(self):
        if self.play_timer.isActive():
            self.play_timer.stop()
            self.play_btn.setText("▶  Phát lịch sử")
            return
        if not self.rows:
            return
        if self.list.currentRow() >= self.list.count() - 1:
            self.list.setCurrentRow(0)
        self.play_btn.setText("Ⅱ  Tạm dừng")
        self._set_play_speed()
        self.play_timer.start()

    def _set_play_speed(self):
        multiplier = float(self.speed.currentText().replace("×", ""))
        self.play_timer.setInterval(max(80, int(650 / multiplier)))

    def _play_next(self):
        self._set_play_speed()
        next_row = self.list.currentRow() + 1
        if next_row >= self.list.count():
            self.play_timer.stop()
            self.play_btn.setText("▶  Phát lịch sử")
            return
        self.list.setCurrentRow(next_row)

    def _compare(self):
        if not self.selected_row:
            return
        current = self.doc.plain_text().splitlines(keepends=True)
        old = self.selected_row[7].splitlines(keepends=True)
        diff = difflib.HtmlDiff(wrapcolumn=95).make_file(old, current, "Snapshot đã chọn", "Nội dung hiện tại")
        dlg = QDialog(self)
        dlg.setWindowTitle("So sánh khác biệt")
        dlg.resize(1050, 720)
        lay = QVBoxLayout(dlg)
        view = QTextBrowser()
        view.setHtml(diff)
        lay.addWidget(view)
        close = SoundButton("Đóng", self.sound)
        close.clicked.connect(dlg.accept)
        lay.addWidget(close, alignment=Qt.AlignmentFlag.AlignRight)
        dlg.exec()

    def _restore(self):
        if not self.selected_row:
            return
        answer = QMessageBox.question(self, "Khôi phục phiên bản", "Thay nội dung hiện tại bằng Snapshot đã chọn? Một mốc mới sẽ được tạo và các mốc sau đó vẫn được giữ.", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if answer != QMessageBox.StandardButton.Yes:
            return
        row = self.selected_row
        try:
            payload = zlib.decompress(row[6]).decode("utf-8")
            if self.doc.mode == "write":
                self.doc.load_content(payload, "html", True)
            else:
                self.doc.load_content(payload, "text", True)
            self.store.add(self.doc.document_id, payload, self.doc.plain_text(), "Manual Restore")
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "Không thể khôi phục", str(exc))


class CrayonFrame(QFrame):
    """A paper panel with slightly irregular double pencil outlines."""
    def paintEvent(self, event):
        if self.window().property("crayonTheme") != "true":
            super().paintEvent(event)
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.fillRect(self.rect(), QColor("#fffefa"))
        rect = self.rect().adjusted(2, 2, -3, -3)
        seed = sum(ord(ch) for ch in (self.objectName() or "panel")) + rect.width() * 7 + rect.height()
        rng = random.Random(seed)
        points = []
        steps = max(12, int((rect.width() + rect.height()) / 42))
        for i in range(steps + 1):
            x = rect.left() + rect.width() * i / steps
            points.append(QPointF(x, rect.top() + rng.uniform(-1.1, 1.1)))
        for i in range(1, steps + 1):
            y = rect.top() + rect.height() * i / steps
            points.append(QPointF(rect.right() + rng.uniform(-1.0, 1.0), y))
        for i in range(1, steps + 1):
            x = rect.right() - rect.width() * i / steps
            points.append(QPointF(x, rect.bottom() + rng.uniform(-1.0, 1.0)))
        for i in range(1, steps):
            y = rect.bottom() - rect.height() * i / steps
            points.append(QPointF(rect.left() + rng.uniform(-1.0, 1.0), y))
        path = QPainterPath()
        path.moveTo(points[0])
        for point in points[1:]:
            path.lineTo(point)
        path.closeSubpath()
        painter.setBrush(QColor("#fffefa"))
        painter.setPen(QPen(QColor("#4a4944"), 2.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.drawPath(path)
        painter.setPen(QPen(QColor(95, 91, 82, 72), 0.85, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.drawPath(path.translated(1.15, 0.7))
        painter.end()


class CrayonGroupBox(QGroupBox):
    """Settings group with hand-drawn graphite border and a clear title gap."""
    def paintEvent(self, event):
        if self.window().property("crayonTheme") != "true":
            super().paintEvent(event)
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.fillRect(self.rect(), QColor("#fffefa"))
        rect = self.rect().adjusted(3, 12, -3, -3)
        title = self.title()
        title_font = self.font()
        title_font.setBold(True)
        painter.setFont(title_font)
        title_width = min(self.width() - 35, painter.fontMetrics().horizontalAdvance(title) + 24)
        gap_start = 16
        gap_end = gap_start + title_width
        rng = random.Random(sum(ord(ch) for ch in title) + self.width())
        path = QPainterPath()
        path.moveTo(rect.left(), rect.top() + 1)
        path.lineTo(gap_start, rect.top() + rng.uniform(-0.7, 0.7))
        path.moveTo(gap_end, rect.top() + rng.uniform(-0.7, 0.7))
        path.lineTo(rect.right(), rect.top() + rng.uniform(-0.6, 0.6))
        path.lineTo(rect.right() + rng.uniform(-0.5, 0.5), rect.bottom())
        path.lineTo(rect.left() + rng.uniform(-0.5, 0.5), rect.bottom() + rng.uniform(-0.5, 0.5))
        path.closeSubpath()
        painter.setPen(QPen(QColor("#4b4943"), 2.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.setBrush(QColor("#fffefa"))
        painter.drawPath(path)
        painter.setPen(QPen(QColor(95, 91, 82, 70), 0.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        painter.drawPath(path.translated(0.9, 0.65))
        painter.setPen(QColor("#202a30"))
        painter.drawText(QRect(12, 0, title_width + 8, 25), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, title)
        painter.end()


class SettingsDialog(QDialog):
    def __init__(self, settings: Settings, sound: SoundEngine, parent=None):
        super().__init__(parent)
        self.settings = settings
        self.sound = sound
        self.setWindowTitle("CrayonNote · Cài đặt")
        self.resize(660, 820)
        self.setProperty("crayonTheme", "true" if settings.get("theme", "crayon") == "crayon" else "false")
        outer = QVBoxLayout(self)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        body = QWidget()
        root = QVBoxLayout(body)
        scroll.setWidget(body)
        outer.addWidget(scroll)
        heading = QLabel("CÀI ĐẶT")
        heading.setObjectName("sectionTitle")
        desc = QLabel("Tùy chỉnh giao diện, âm thanh và trải nghiệm soạn thảo.")
        desc.setObjectName("muted")
        root.addWidget(heading)
        root.addWidget(desc)

        appearance = CrayonGroupBox("Giao diện")
        form = QFormLayout(appearance)
        self.theme = QComboBox()
        self.theme.addItem("Crayon · Paper Sketch", "crayon")
        self.theme.addItem("Dark · Midnight", "dark")
        self.theme.addItem("Light · Paper", "light")
        self.theme.addItem("Cyber · Neon", "cyber")
        self.theme.setCurrentIndex(max(0, self.theme.findData(settings.get("theme", "crayon"))))
        form.addRow("Theme", self.theme)
        root.addWidget(appearance)

        startup = CrayonGroupBox("Khởi động cùng Windows")
        startup_layout = QVBoxLayout(startup)
        self.startup = QCheckBox("Tự khởi động CrayonNote khi bật máy · chạy ngầm ở khay hệ thống")
        self.startup.setChecked(bool(settings.get("launch_at_startup", False)))
        self.startup.setEnabled(sys.platform == "win32")
        self.startup.setToolTip(r"Đăng ký trong HKCU\Software\Microsoft\Windows\CurrentVersion\Run; không cần quyền Administrator.")
        startup_layout.addWidget(self.startup)
        startup_note = QLabel("Mặc định bật trên Windows theo yêu cầu. Sau lần đầu chạy CrayonNote, ứng dụng sẽ tự đăng ký khởi động cùng Windows và ẩn vào khay hệ thống sau mỗi lần đăng nhập. Sound to My Keyboard chỉ phát tiếng nếu công tắc âm bàn phím cũng đang bật. Có thể tắt mục này bất cứ lúc nào tại đây.")
        startup_note.setObjectName("muted")
        startup_note.setWordWrap(True)
        startup_layout.addWidget(startup_note)
        root.addWidget(startup)

        audio = CrayonGroupBox("Âm thanh · Sound effects")
        af = QVBoxLayout(audio)
        self.keyboard_sound = QCheckBox("Sound to My Keyboard · Âm thanh cho bàn phím vật lý")
        self.keyboard_sound.setToolTip("Phát âm thanh khi nhấn phím vật lý ở bất kỳ ứng dụng nào. CrayonNote chỉ nhận mã phím để phát âm thanh, không ghi hay lưu nội dung bạn gõ.")
        self.keyboard_style = QComboBox()
        self.keyboard_style.addItem("Creamy ASMR", "creamy")
        self.keyboard_style.addItem("Chocolate", "chocolate")
        self.keyboard_style.addItem("Silver", "silver")
        self.keyboard_style.setCurrentIndex(max(0, self.keyboard_style.findData(settings.get("keyboard_sound_style", "creamy"))))
        self.hover = QCheckBox("Tiếng chạm / rê vào nút")
        self.click = QCheckBox("Tiếng bấm nút · Click")
        self.keyboard_sound.setChecked(settings.get("sound_to_my_keyboard", False))
        self.hover.setChecked(settings.get("hover_sound", True))
        self.click.setChecked(settings.get("click_sound", True))
        af.addWidget(self.keyboard_sound)
        keyboard_style_row = QHBoxLayout()
        keyboard_style_row.addWidget(QLabel("Bộ âm thanh bàn phím"))
        keyboard_style_row.addWidget(self.keyboard_style, 1)
        af.addLayout(keyboard_style_row)
        repeat_row = QHBoxLayout()
        repeat_row.addWidget(QLabel("Tốc độ âm khi giữ phím"))
        self.repeat_rate = QComboBox()
        self.repeat_rate.addItem("Dịu nhẹ · 140 ms", 140)
        self.repeat_rate.addItem("Cân bằng · 115 ms", 115)
        self.repeat_rate.addItem("Nhanh · 85 ms", 85)
        self.repeat_rate.setCurrentIndex(max(0, self.repeat_rate.findData(int(settings.get("keyboard_repeat_interval_ms", 115)))))
        repeat_row.addWidget(self.repeat_rate, 1)
        af.addLayout(repeat_row)
        self.repeat_held = QCheckBox("Lặp âm khi giữ phím · mặc định chỉ phát một tiếng mỗi lần nhấn")
        self.repeat_held.setChecked(bool(settings.get("keyboard_repeat_while_held", False)))
        af.addWidget(self.repeat_held)
        self.repeat_ramp = QCheckBox("Tăng dần tốc độ khi giữ phím · chậm → nhanh")
        self.repeat_ramp.setChecked(bool(settings.get("keyboard_repeat_ramp", True)))
        self.repeat_ramp.setEnabled(self.repeat_held.isChecked())
        self.repeat_held.toggled.connect(self.repeat_ramp.setEnabled)
        af.addWidget(self.repeat_ramp)
        sound_note = QLabel("Hỗ trợ phím chữ, số, F1–F24, Shift/Ctrl/Alt, mũi tên, numpad và phím đặc biệt. Mặc định giữ phím chỉ phát một tiếng; có thể bật lặp bên trên. Không lưu nội dung gõ.")
        sound_note.setObjectName("muted")
        sound_note.setWordWrap(True)
        af.addWidget(sound_note)
        af.addWidget(self.hover)
        af.addWidget(self.click)
        volume_row = QHBoxLayout()
        volume_row.addWidget(QLabel("Âm lượng"))
        self.volume = QSlider(Qt.Orientation.Horizontal)
        self.volume.setRange(0, 100)
        self.volume.setValue(int(settings.get("sound_volume", 32)))
        self.volume_label = QLabel(f"{self.volume.value()}%")
        self.volume.valueChanged.connect(lambda v: self.volume_label.setText(f"{v}%"))
        self.volume.valueChanged.connect(sound.update_volume)
        volume_row.addWidget(self.volume, 1)
        volume_row.addWidget(self.volume_label)
        af.addLayout(volume_row)
        root.addWidget(audio)

        mouse_audio = CrayonGroupBox("Mouse Sound · Âm thanh chuột")
        maf = QVBoxLayout(mouse_audio)
        self.mouse_sound = QCheckBox("Mouse Click Sound · Âm thanh cho chuột vật lý")
        self.mouse_sound.setToolTip("Phát âm thanh khi bấm chuột trái, phải, giữa, nút phụ hoặc cuộn bánh xe ở mọi ứng dụng Windows.")
        self.mouse_sound.setChecked(bool(settings.get("sound_to_my_mouse", False)))
        self.mouse_pack = QComboBox()
        mouse_index = read_json(resource_path("assets/mouse_sounds/index.json"), {})
        for pack_id, info in mouse_index.get("packs", {}).items():
            self.mouse_pack.addItem(str(info.get("name", pack_id)), pack_id)
        if self.mouse_pack.count() == 0:
            self.mouse_pack.addItem("normal", "normal")
        self.mouse_pack.setCurrentIndex(max(0, self.mouse_pack.findData(settings.get("mouse_sound_pack", "normal"))))
        maf.addWidget(self.mouse_sound)
        mouse_pack_row = QHBoxLayout()
        mouse_pack_row.addWidget(QLabel("Bộ âm thanh chuột"))
        mouse_pack_row.addWidget(self.mouse_pack, 1)
        maf.addLayout(mouse_pack_row)
        self.mouse_left = QCheckBox("Chuột trái")
        self.mouse_right = QCheckBox("Chuột phải")
        self.mouse_middle = QCheckBox("Nút giữa / bánh xe")
        self.mouse_side = QCheckBox("Nút phụ Mouse 4–8")
        self.mouse_wheel = QCheckBox("Cuộn bánh xe")
        for widget, key in (
            (self.mouse_left, "mouse_left_enabled"),
            (self.mouse_right, "mouse_right_enabled"),
            (self.mouse_middle, "mouse_middle_enabled"),
            (self.mouse_side, "mouse_side_enabled"),
            (self.mouse_wheel, "mouse_wheel_enabled"),
        ):
            widget.setChecked(bool(settings.get(key, True)))
            maf.addWidget(widget)
        mouse_note = QLabel("Chỉ xử lý loại thao tác chuột để chọn âm thanh; không ghi tọa độ, hình ảnh màn hình hay nội dung bạn nhập.")
        mouse_note.setObjectName("muted")
        mouse_note.setWordWrap(True)
        maf.addWidget(mouse_note)
        root.addWidget(mouse_audio)

        editor = CrayonGroupBox("Soạn thảo")
        ef = QFormLayout(editor)
        self.font = QFontComboBox()
        self.font.setCurrentFont(QFont(settings.get("editor_font", "Cascadia Code")))
        self.font_size = QSpinBox()
        self.font_size.setRange(8, 36)
        self.font_size.setValue(int(settings.get("editor_size", 12)))
        ef.addRow("Phông chữ", self.font)
        ef.addRow("Cỡ chữ", self.font_size)
        root.addWidget(editor)

        button_row = QHBoxLayout()
        button_row.addStretch(1)
        cancel_btn = SoundButton("Hủy", sound)
        save_btn = SoundButton("Lưu cài đặt", sound, accent=True)
        cancel_btn.clicked.connect(self.reject)
        save_btn.clicked.connect(self._save)
        button_row.addWidget(cancel_btn)
        button_row.addWidget(save_btn)
        root.addLayout(button_row)

    def _save(self):
        startup_enabled = self.startup.isChecked()
        if sys.platform == "win32":
            ok, message = configure_windows_autostart(startup_enabled)
            if not ok:
                QMessageBox.warning(self, "Khởi động cùng Windows", message)
                # Keep the saved state aligned with the previous registry state.
                startup_enabled = bool(self.settings.get("launch_at_startup", False))
                self.startup.setChecked(startup_enabled)
        self.settings.values.update({
            "theme": self.theme.currentData(),
            "launch_at_startup": startup_enabled,
            "sound_to_my_keyboard": self.keyboard_sound.isChecked(),
            "keyboard_sound_style": self.keyboard_style.currentData(),
            "sound_to_my_mouse": self.mouse_sound.isChecked(),
            "mouse_sound_pack": self.mouse_pack.currentData(),
            "mouse_left_enabled": self.mouse_left.isChecked(),
            "mouse_right_enabled": self.mouse_right.isChecked(),
            "mouse_middle_enabled": self.mouse_middle.isChecked(),
            "mouse_side_enabled": self.mouse_side.isChecked(),
            "mouse_wheel_enabled": self.mouse_wheel.isChecked(),
            "keyboard_repeat_while_held": self.repeat_held.isChecked(),
            "keyboard_repeat_interval_ms": int(self.repeat_rate.currentData()),
            "keyboard_repeat_ramp": self.repeat_ramp.isChecked(),
            "hover_sound": self.hover.isChecked(),
            "click_sound": self.click.isChecked(),
            "sound_volume": self.volume.value(),
            "editor_font": self.font.currentFont().family(),
            "editor_size": self.font_size.value(),
        })
        self.settings.save()
        self.accept()


THEMES = {
    "crayon": """
        QWidget { background: #fffefa; color: #202b31; font-family: 'Segoe UI'; font-size: 10pt; }
        QMainWindow { background: #fbfaf5; }
        QMenuBar { background: #fbfaf5; color: #27323a; border: 0; padding: 4px 10px; }
        QMenuBar::item { padding: 6px 11px; border-radius: 6px; }
        QMenuBar::item:selected, QMenu::item:selected { background: #dceaf4; color: #163b57; }
        QMenu { background: #fffefa; border: 2px solid #4d4b45; padding: 5px; }
        QMenu::item { padding: 7px 23px 7px 11px; border-radius: 5px; }
        QFrame#topPanel, QFrame#sidePanel, QFrame#editorPanel { background: #fffefa; border: 2px solid transparent; border-radius: 14px; }
        QLabel#brand { color: #315c78; font-size: 16pt; font-weight: 750; }
        QLabel#muted { color: #6b6c67; }
        QLabel#sectionTitle { color: #202b31; font-size: 18pt; font-weight: 800; letter-spacing: 0.3px; }
        QPushButton, QToolButton { background: qlineargradient(x1:0,y1:0,x2:1,y2:1,stop:0 #fffefa,stop:0.66 #f3f5f4,stop:1 #e6eef3); color: #27333a; border: 1.7px solid #55534d; border-radius: 9px; padding: 7px 12px; }
        QPushButton:hover, QToolButton:hover { background: #e4f0f8; border-color: #397eaa; }
        QPushButton:pressed, QToolButton:pressed { background: #d3e7f4; }
        QPushButton[accent="true"] { background: #3584c2; color: white; border: 2px solid #315d7e; font-weight: 650; }
        QPushButton[accent="true"]:hover { background: #4a96d0; }
        QLineEdit, QComboBox, QSpinBox { background: #fffefa; color: #202b31; border: 1.7px solid #595750; border-radius: 8px; padding: 7px 9px; selection-background-color: #a9d2ef; }
        QComboBox::drop-down { border: 0; width: 24px; }
        QTabWidget::pane { border: 0; background: #fffefa; }
        QTabBar::tab { background: #f1f0e9; color: #424742; padding: 8px 15px; margin: 3px 4px 0 0; border: 1.4px solid #58564f; border-bottom: 0; border-top-left-radius: 9px; border-top-right-radius: 9px; }
        QTabBar::tab:selected { background: #fffefa; color: #1c303d; border-color: #343a3c; }
        QTextEdit, QPlainTextEdit { background: #fffefa; color: #53636b; border: 0; padding: 15px; selection-background-color: #c3dff2; selection-color: #344b5a; font-family: 'Cascadia Code'; }
        QListWidget { background: #fffefa; border: 1.5px solid #5b5952; border-radius: 9px; padding: 6px; }
        QListWidget::item { padding: 10px; border-radius: 7px; }
        QListWidget::item:selected { background: #dcebf5; }
        QGroupBox { border: 2px solid #55534d; border-radius: 13px; margin-top: 13px; padding: 12px; font-weight: 600; }
        QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 6px; color: #242d30; }
        QCheckBox { spacing: 9px; }
        QCheckBox::indicator { width: 17px; height: 17px; border: 1.6px solid #57554f; border-radius: 4px; background: #fffefa; }
        QCheckBox::indicator:checked { background: #3989c6; border: 1.6px solid #315d7e; }
        QSlider::groove:horizontal { height: 5px; background: #c9d6dc; border-radius: 3px; }
        QSlider::handle:horizontal { background: #398ac7; border: 1px solid #315d7e; width: 15px; margin: -5px 0; border-radius: 7px; }
        QStatusBar { background: #f7f6f0; color: #646b6c; border-top: 1px solid #d6d3ca; }
        QSplitter::handle { background: #c9c7bf; width: 2px; }
    """,
    "dark": """
        QWidget { background: #101521; color: #e7ecf5; font-family: 'Segoe UI'; font-size: 10pt; }
        QMainWindow { background: #0c111b; }
        QMenuBar { background: #101521; color: #bac6d8; border: 0; padding: 5px 8px; }
        QMenuBar::item { padding: 7px 11px; border-radius: 7px; }
        QMenuBar::item:selected, QMenu::item:selected { background: #263750; color: #ffffff; }
        QMenu { background: #192233; border: 1px solid #2b3a50; padding: 6px; }
        QMenu::item { padding: 8px 26px 8px 12px; border-radius: 6px; }
        QFrame#topPanel, QFrame#sidePanel { background: #151d2b; border: 1px solid #263348; border-radius: 15px; }
        QFrame#editorPanel { background: #121a27; border: 1px solid #263348; border-radius: 16px; }
        QLabel#brand { color: #f3f7ff; font-size: 15pt; font-weight: 700; }
        QLabel#muted { color: #8493aa; }
        QLabel#sectionTitle { color: #f2f6ff; font-size: 17pt; font-weight: 700; letter-spacing: 1px; }
        QPushButton, QToolButton { background: #202b3d; color: #dce6f6; border: 1px solid #314158; border-radius: 9px; padding: 8px 13px; }
        QPushButton:hover, QToolButton:hover { background: #2a3b55; border-color: #4e6b91; }
        QPushButton:pressed, QToolButton:pressed { background: #172236; }
        QPushButton[accent="true"] { background: #4c82ef; border: 1px solid #5d91ff; color: white; font-weight: 600; }
        QPushButton[accent="true"]:hover { background: #6395ff; }
        QLineEdit, QComboBox, QSpinBox { background: #0d1420; border: 1px solid #2b3b52; border-radius: 8px; padding: 8px 10px; selection-background-color: #4c82ef; }
        QComboBox::drop-down { border: 0; width: 24px; }
        QTabWidget::pane { border: 0; background: transparent; }
        QTabBar::tab { background: #151e2c; color: #91a0b7; padding: 10px 18px; margin: 3px 4px 0 0; border: 1px solid #253247; border-bottom: 0; border-top-left-radius: 10px; border-top-right-radius: 10px; }
        QTabBar::tab:selected { background: #202d40; color: #ffffff; border-color: #3e5575; }
        QTextEdit, QPlainTextEdit { background: #111925; color: #e5ebf5; border: 0; padding: 16px; selection-background-color: #355b91; font-family: 'Cascadia Code'; }
        QListWidget { background: #121b29; border: 1px solid #293950; border-radius: 10px; padding: 6px; }
        QListWidget::item { padding: 11px; border-radius: 8px; }
        QListWidget::item:selected { background: #2c4262; }
        QGroupBox { border: 1px solid #2a3a51; border-radius: 12px; margin-top: 13px; padding: 13px; font-weight: 600; }
        QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 6px; color: #9eb4d3; }
        QCheckBox { spacing: 10px; }
        QSlider::groove:horizontal { height: 6px; background: #2c3a50; border-radius: 3px; }
        QSlider::handle:horizontal { background: #70a0ff; width: 15px; margin: -5px 0; border-radius: 7px; }
        QStatusBar { background: #151d2b; color: #8292aa; border-top: 1px solid #28364a; }
        QSplitter::handle { background: #263348; width: 1px; }
    """,
    "light": """
        QWidget { background: #f2f5fa; color: #243047; font-family: 'Segoe UI'; font-size: 10pt; }
        QMainWindow { background: #e9eef6; }
        QMenuBar { background: #f7f9fc; color: #34435c; border: 0; padding: 5px 8px; }
        QMenuBar::item { padding: 7px 11px; border-radius: 7px; }
        QMenuBar::item:selected, QMenu::item:selected { background: #dce8fb; }
        QMenu { background: #ffffff; border: 1px solid #d8e0ed; padding: 6px; }
        QMenu::item { padding: 8px 26px 8px 12px; border-radius: 6px; }
        QFrame#topPanel, QFrame#sidePanel { background: #ffffff; border: 1px solid #dce3ed; border-radius: 15px; }
        QFrame#editorPanel { background: #ffffff; border: 1px solid #dce3ed; border-radius: 16px; }
        QLabel#brand, QLabel#sectionTitle { color: #1d2a40; font-weight: 700; }
        QLabel#brand { font-size: 15pt; } QLabel#sectionTitle { font-size: 17pt; }
        QLabel#muted { color: #8290a5; }
        QPushButton, QToolButton { background: #f0f4fa; color: #34445d; border: 1px solid #d8e1ed; border-radius: 9px; padding: 8px 13px; }
        QPushButton:hover, QToolButton:hover { background: #e3edfc; border-color: #adc5ec; }
        QPushButton[accent="true"] { background: #3978e8; color: white; border: 1px solid #3978e8; font-weight: 600; }
        QLineEdit, QComboBox, QSpinBox { background: #ffffff; border: 1px solid #d7e0ed; border-radius: 8px; padding: 8px 10px; }
        QTabBar::tab { background: #e8edf5; color: #718098; padding: 10px 18px; margin: 3px 4px 0 0; border-top-left-radius: 10px; border-top-right-radius: 10px; }
        QTabBar::tab:selected { background: #ffffff; color: #263750; }
        QTextEdit, QPlainTextEdit { background: #ffffff; color: #263247; border: 0; padding: 16px; font-family: 'Cascadia Code'; }
        QListWidget { background: #ffffff; border: 1px solid #dce3ed; border-radius: 10px; padding: 6px; }
        QListWidget::item { padding: 11px; border-radius: 8px; }
        QListWidget::item:selected { background: #e2edff; }
        QGroupBox { border: 1px solid #d5dfeb; border-radius: 12px; margin-top: 13px; padding: 13px; }
        QCheckBox { spacing: 10px; }
        QSlider::groove:horizontal { height: 6px; background: #dce4ef; border-radius: 3px; }
        QSlider::handle:horizontal { background: #3978e8; width: 15px; margin: -5px 0; border-radius: 7px; }
        QStatusBar { background: #ffffff; color: #75849b; border-top: 1px solid #dce3ed; }
    """,
    "cyber": """
        QWidget { background: #090d18; color: #e8f9ff; font-family: 'Segoe UI'; font-size: 10pt; }
        QMainWindow { background: #070b13; }
        QMenuBar { background: #101428; color: #a9f9ff; border: 0; padding: 5px 8px; }
        QMenuBar::item { padding: 7px 11px; border-radius: 7px; }
        QMenuBar::item:selected, QMenu::item:selected { background: #20274a; color: #ffffff; }
        QMenu { background: #10162b; border: 1px solid #31406d; padding: 6px; }
        QMenu::item { padding: 8px 26px 8px 12px; border-radius: 6px; }
        QFrame#topPanel, QFrame#sidePanel { background: #10162a; border: 1px solid #263c65; border-radius: 15px; }
        QFrame#editorPanel { background: #0d1425; border: 1px solid #29466f; border-radius: 16px; }
        QLabel#brand, QLabel#sectionTitle { color: #c5fbff; font-weight: 700; }
        QLabel#brand { font-size: 15pt; } QLabel#sectionTitle { font-size: 17pt; }
        QLabel#muted { color: #6a8ba8; }
        QPushButton, QToolButton { background: #151f38; color: #b9faff; border: 1px solid #2c527c; border-radius: 9px; padding: 8px 13px; }
        QPushButton:hover, QToolButton:hover { background: #1e2d50; border-color: #29d9e8; }
        QPushButton[accent="true"] { background: #792ce5; color: white; border: 1px solid #ba6cff; font-weight: 600; }
        QLineEdit, QComboBox, QSpinBox { background: #0a1222; border: 1px solid #2b486e; border-radius: 8px; padding: 8px 10px; }
        QTabBar::tab { background: #121b32; color: #7098ad; padding: 10px 18px; margin: 3px 4px 0 0; border-top-left-radius: 10px; border-top-right-radius: 10px; }
        QTabBar::tab:selected { background: #1b2b49; color: #aefaff; border: 1px solid #2ec8d7; }
        QTextEdit, QPlainTextEdit { background: #0c1425; color: #d8faff; border: 0; padding: 16px; font-family: 'Cascadia Code'; }
        QListWidget { background: #0c1529; border: 1px solid #29466f; border-radius: 10px; padding: 6px; }
        QListWidget::item { padding: 11px; border-radius: 8px; }
        QListWidget::item:selected { background: #272754; }
        QGroupBox { border: 1px solid #29466f; border-radius: 12px; margin-top: 13px; padding: 13px; }
        QCheckBox { spacing: 10px; }
        QSlider::groove:horizontal { height: 6px; background: #253754; border-radius: 3px; }
        QSlider::handle:horizontal { background: #2ce1e8; width: 15px; margin: -5px 0; border-radius: 7px; }
        QStatusBar { background: #10162a; color: #6f9db8; border-top: 1px solid #263c65; }
    """,
}

THEME_STATE_STYLES = """
    QPushButton:checked, QToolButton:checked {
        background: #315a92; color: #ffffff; border: 1px solid #6fa0ff;
    }
    QToolButton[complete="true"] {
        background: #183b36; color: #9de7c8; border: 1px solid #3d9b7a;
    }
"""


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = Settings()
        if sys.platform == "win32":
            # Register on first launch and refresh the path if the user moved the EXE.
            # A saved False removes any stale Run entry.
            ok, startup_message = configure_windows_autostart(
                bool(self.settings.get("launch_at_startup", False))
            )
            if ok and self.settings.get("launch_at_startup", False):
                self.settings.save()
        self.sound = SoundEngine(self.settings)
        self.history = HistoryStore(DB_PATH)
        self.setWindowTitle(f"{APP_NAME} · Studio Edition v{APP_VERSION}")
        self.setWindowIcon(QIcon(str(resource_path("assets/crayonnote_icon.png"))))
        self.resize(1420, 900)
        self.setMinimumSize(980, 650)
        self._restore_window_geometry()
        self.setAcceptDrops(True)
        self._allow_exit = False
        self._tray_notice_shown = False
        self._build_menus()
        self._build_ui()
        self._connect_actions()
        self._apply_theme()
        self._restore_session()
        self.keyboard_bridge = KeyboardSoundBridge(self)
        self.keyboard_bridge.key_event.connect(
            self._on_global_keyboard_event, Qt.ConnectionType.QueuedConnection
        )
        self.keyboard_hook = GlobalKeyboardHook(self.keyboard_bridge)
        self.mouse_bridge = MouseSoundBridge(self)
        self.mouse_bridge.mouse_event.connect(self._on_global_mouse_event, Qt.ConnectionType.QueuedConnection)
        self.mouse_hook = GlobalMouseHook(self.mouse_bridge)
        self._setup_system_tray()
        self.key_sound_repeat_timer = QTimer(self)
        self.key_sound_repeat_timer.setInterval(10)
        self.key_sound_repeat_timer.timeout.connect(self.sound.repeat_held_keys)
        self._sync_keyboard_sound_controls(bool(self.settings.get("sound_to_my_keyboard", False)))
        self._sync_mouse_sound_controls(bool(self.settings.get("sound_to_my_mouse", False)))
        if self.settings.get("sound_to_my_keyboard", False):
            QTimer.singleShot(250, lambda: self.set_keyboard_sound_enabled(bool(self.settings.get("sound_to_my_keyboard", False)), persist=False))
        if self.settings.get("sound_to_my_mouse", False):
            QTimer.singleShot(350, lambda: self.set_mouse_sound_enabled(bool(self.settings.get("sound_to_my_mouse", False)), persist=False))
        self.session_timer = QTimer(self)
        self.session_timer.setInterval(4000)
        self.session_timer.timeout.connect(self._save_session)
        self.session_timer.start()
        self._update_status()

    def _restore_window_geometry(self):
        """Restore the last window size/position saved in settings.json."""
        saved = self.settings.get("window_geometry", "")
        if isinstance(saved, str) and saved:
            try:
                self.restoreGeometry(QByteArray.fromHex(saved.encode("ascii")))
            except Exception:
                # Keep the safe default geometry if stored data is invalid.
                pass

    def _save_window_geometry(self):
        """Persist window geometry without overwriting it while hidden in the tray."""
        try:
            if self.isVisible():
                geometry = self.saveGeometry()
                self.settings.values["window_geometry"] = bytes(geometry.toHex()).decode("ascii")
                self.settings.save()
        except Exception:
            pass

    def _build_menus(self):
        bar = self.menuBar()
        file_menu = bar.addMenu("File")
        self._action(file_menu, "New Document", "Ctrl+N", lambda: self.new_document("write"))
        self._action(file_menu, "New Code File", "Ctrl+Shift+N", lambda: self.new_document("code"))
        self._action(file_menu, "New Window", "Ctrl+Alt+N", self.new_window)
        file_menu.addSeparator()
        self._action(file_menu, "Open…", "Ctrl+O", self.open_file)
        self._action(file_menu, "Save", "Ctrl+S", self.save_file)
        self._action(file_menu, "Save As…", "Ctrl+Shift+S", self.save_as)
        self._action(file_menu, "Save All", "", self.save_all)
        file_menu.addSeparator()
        self._action(file_menu, "Print…", "Ctrl+P", self.print_document)
        self._action(file_menu, "Close Tab", "Ctrl+W", self.close_current_tab)
        self._action(file_menu, "Thoát hoàn toàn", "Ctrl+Q", self.request_exit)

        edit_menu = bar.addMenu("Edit")
        self._action(edit_menu, "Undo", "Ctrl+Z", lambda: self._editor_call("undo"))
        self._action(edit_menu, "Redo", "Ctrl+Y", lambda: self._editor_call("redo"))
        edit_menu.addSeparator()
        self._action(edit_menu, "Cut", "Ctrl+X", lambda: self._editor_call("cut"))
        self._action(edit_menu, "Copy", "Ctrl+C", lambda: self._editor_call("copy"))
        self._action(edit_menu, "Paste", "Ctrl+V", lambda: self._editor_call("paste"))
        self._action(edit_menu, "Select All", "Ctrl+A", lambda: self._editor_call("selectAll"))
        edit_menu.addSeparator()
        self._action(edit_menu, "Find", "Ctrl+F", self.find_text)
        self._action(edit_menu, "Replace", "Ctrl+H", self.replace_text)
        self._action(edit_menu, "Go To Line", "Ctrl+G", self.go_to_line)
        self._action(edit_menu, "Time / Date", "F5", self.insert_datetime)

        format_menu = bar.addMenu("Format")
        self._action(format_menu, "Bold", "Ctrl+B", lambda: self._format_text("bold"))
        self._action(format_menu, "Italic", "Ctrl+I", lambda: self._format_text("italic"))
        self._action(format_menu, "Underline", "Ctrl+U", lambda: self._format_text("underline"))
        self._action(format_menu, "Font…", "Ctrl+Shift+F", self.choose_font)

        view_menu = bar.addMenu("View")
        self._action(view_menu, "Zoom In", "Ctrl++", lambda: self.zoom(1))
        self._action(view_menu, "Zoom Out", "Ctrl+-", lambda: self.zoom(-1))
        self._action(view_menu, "Reset Zoom", "Ctrl+0", lambda: self.zoom(0))
        self._action(view_menu, "Time Travel History", "Ctrl+Shift+T", self.show_timeline)

        tools_menu = bar.addMenu("Tools")
        self._action(tools_menu, "Settings…", "", self.show_settings)
        self.keyboard_sound_action = QAction("Sound to My Keyboard", self)
        self.keyboard_sound_action.setCheckable(True)
        tools_menu.addAction(self.keyboard_sound_action)
        self.mouse_sound_action = QAction("Mouse Click Sound", self)
        self.mouse_sound_action.setCheckable(True)
        tools_menu.addAction(self.mouse_sound_action)
        self._action(tools_menu, "Open Data Folder", "", self.open_data_folder)

    def _action(self, menu, text, shortcut, callback):
        action = QAction(text, self)
        if shortcut:
            action.setShortcut(QKeySequence(shortcut))
        action.triggered.connect(callback)
        menu.addAction(action)
        return action

    def new_window(self):
        # Launch another independent application window. Works both from source and PyInstaller EXE.
        try:
            import subprocess
            if getattr(sys, "frozen", False):
                subprocess.Popen([sys.executable])
            else:
                subprocess.Popen([sys.executable, str(Path(__file__).resolve())])
        except Exception as exc:
            QMessageBox.warning(self, "New Window", f"Không thể mở cửa sổ mới: {exc}")

    def _build_ui(self):
        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(14, 10, 14, 10)
        root.setSpacing(10)
        self.setCentralWidget(central)

        self.top_panel = CrayonFrame()
        self.top_panel.setObjectName("topPanel")
        top = QHBoxLayout(self.top_panel)
        top.setContentsMargins(16, 10, 16, 10)
        top.setSpacing(9)
        brand_icon = QLabel()
        brand_icon.setPixmap(QIcon(str(resource_path("assets/crayonnote_icon.png"))).pixmap(QSize(42, 42)))
        brand_icon.setFixedSize(42, 42)
        brand = QLabel("CrayonNote")
        brand.setObjectName("brand")
        top.addWidget(brand_icon)
        top.addWidget(brand)
        top.addSpacing(18)
        self.new_write_btn = SoundButton("＋  Viết tài liệu", self.sound, accent=True)
        self.new_code_btn = SoundButton("‹/›  Lập trình", self.sound)
        top.addWidget(self.new_write_btn)
        top.addWidget(self.new_code_btn)
        top.addStretch(1)
        self.open_btn = SoundButton("Mở file", self.sound)
        self.save_btn = SoundButton("Lưu", self.sound)
        self.history_btn = SoundButton("  Lịch sử", self.sound)
        self.history_btn.setIcon(QIcon(str(resource_path("assets/time_travel_icon.png"))))
        self.history_btn.setIconSize(QSize(23, 23))
        self.keyboard_sound_btn = SoundButton("⌨  Sound to My Keyboard: OFF", self.sound)
        self.keyboard_sound_btn.setCheckable(True)
        self.keyboard_sound_btn.setToolTip("Bật/tắt âm thanh cho mọi phím vật lý trên Windows, kể cả khi CrayonNote không ở cửa sổ hiện tại.")
        self.mouse_sound_btn = SoundButton("🖱  Mouse Click Sound: OFF", self.sound)
        self.mouse_sound_btn.setCheckable(True)
        self.mouse_sound_btn.setToolTip("Bật/tắt âm thanh chuột vật lý toàn hệ thống, kể cả khi CrayonNote chạy nền.")
        self.settings_btn = SoundButton("⚙  Settings", self.sound)
        top.addWidget(self.open_btn)
        top.addWidget(self.save_btn)
        top.addWidget(self.history_btn)
        top.addWidget(self.keyboard_sound_btn)
        top.addWidget(self.mouse_sound_btn)
        top.addWidget(self.settings_btn)
        root.addWidget(self.top_panel)

        content = QHBoxLayout()
        content.setSpacing(10)
        self.side_panel = CrayonFrame()
        self.side_panel.setObjectName("sidePanel")
        self.side_panel.setFixedWidth(190)
        side = QVBoxLayout(self.side_panel)
        side.setContentsMargins(12, 17, 12, 12)
        side.setSpacing(8)
        nav_label = QLabel("WORKSPACE")
        nav_label.setObjectName("muted")
        nav_label.setStyleSheet("font-size:8pt;font-weight:700;letter-spacing:1px;padding:4px 8px;")
        side.addWidget(nav_label)
        self.nav_docs = SoundButton("▤   Tài liệu", self.sound)
        self.nav_code = SoundButton("⌘   Code Studio", self.sound)
        self.nav_history = SoundButton("   Time Travel", self.sound)
        self.nav_history.setIcon(QIcon(str(resource_path("assets/time_travel_icon.png"))))
        self.nav_history.setIconSize(QSize(22, 22))
        self.nav_keyboard_sound = SoundButton("⌨   Sound to My Keyboard: OFF", self.sound)
        self.nav_keyboard_sound.setCheckable(True)
        self.nav_keyboard_sound.setToolTip("Bật/tắt âm thanh bàn phím vật lý toàn hệ thống.")
        self.nav_recent = SoundButton("↻   Gần đây", self.sound)
        for b in (self.nav_docs, self.nav_code, self.nav_history, self.nav_keyboard_sound, self.nav_recent):
            b.setMinimumHeight(42)
            b.setStyleSheet(b.styleSheet() + "QPushButton{text-align:left;padding-left:12px;}")
            side.addWidget(b)
        side.addStretch(1)
        mini = QLabel("CRAYONNOTE STUDIO\nWrite  ·  Code  ·  Time Travel  ·  Keyboard Sound")
        mini.setObjectName("muted")
        mini.setStyleSheet("font-size:8pt;padding:8px;")
        side.addWidget(mini)
        content.addWidget(self.side_panel)

        self.editor_panel = CrayonFrame()
        self.editor_panel.setObjectName("editorPanel")
        editor_layout = QVBoxLayout(self.editor_panel)
        editor_layout.setContentsMargins(9, 8, 9, 9)
        editor_layout.setSpacing(5)
        self.tab_widget = QTabWidget()
        self.tab_widget.setTabsClosable(True)
        self.tab_widget.setMovable(True)
        self.tab_widget.setDocumentMode(True)
        self.tab_widget.tabCloseRequested.connect(self.close_tab)
        self.tab_widget.currentChanged.connect(self._current_tab_changed)
        editor_layout.addWidget(self.tab_widget, 1)

        self.rich_toolbar = QWidget()
        rt = QHBoxLayout(self.rich_toolbar)
        rt.setContentsMargins(8, 3, 8, 5)
        rt.setSpacing(5)
        self.font_combo = QFontComboBox()
        self.font_combo.setMaximumWidth(180)
        self.font_size_combo = QComboBox()
        self.font_size_combo.setEditable(True)
        self.font_size_combo.addItems(["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "36", "48", "72"])
        self.font_size_combo.setCurrentText(str(self.settings.get("editor_size", 12)))
        self.bold_btn = SoundButton("B", self.sound)
        self.bold_btn.setStyleSheet("font-weight:800;min-width:30px;")
        self.italic_btn = SoundButton("I", self.sound)
        self.italic_btn.setStyleSheet("font-style:italic;min-width:30px;")
        self.underline_btn = SoundButton("U", self.sound)
        self.underline_btn.setStyleSheet("text-decoration:underline;min-width:30px;")
        self.color_btn = SoundButton("A ▾", self.sound)
        self.highlight_btn = SoundButton("▰", self.sound)
        self.align_left_btn = SoundButton("☰", self.sound)
        self.align_center_btn = SoundButton("≡", self.sound)
        self.align_right_btn = SoundButton("☷", self.sound)
        self.bullet_btn = SoundButton("•  List", self.sound)
        self.heading_combo = QComboBox()
        self.heading_combo.addItems(["Normal", "Heading 1", "Heading 2", "Heading 3"])
        for w in (self.font_combo, self.font_size_combo, self.bold_btn, self.italic_btn, self.underline_btn, self.color_btn, self.highlight_btn, self.align_left_btn, self.align_center_btn, self.align_right_btn, self.bullet_btn, self.heading_combo):
            rt.addWidget(w)
        rt.addStretch(1)
        editor_layout.insertWidget(0, self.rich_toolbar)

        self.code_toolbar = QWidget()
        ct = QHBoxLayout(self.code_toolbar)
        ct.setContentsMargins(8, 3, 8, 5)
        ct.setSpacing(7)
        code_label = QLabel("CODE EDITOR")
        code_label.setStyleSheet("font-weight:700;letter-spacing:1px;color:#7faaff;")
        self.code_toggle = SoundButton("CODE: ON", self.sound, accent=True)
        self.code_toggle.setCheckable(True)
        self.code_toggle.setChecked(True)
        self.code_language_panel = QWidget()
        lang_layout = QHBoxLayout(self.code_language_panel)
        lang_layout.setContentsMargins(0, 0, 0, 0)
        lang_layout.setSpacing(5)
        self.code_language_group = QButtonGroup(self)
        self.code_language_group.setExclusive(True)
        self.code_language_buttons = {}
        self.code_language_names = {
            "python": "Python", "javascript": "JavaScript", "json": "JSON",
            "html": "HTML", "css": "CSS",
        }
        for key, label in self.code_language_names.items():
            button = SoundButton(label, self.sound)
            button.setCheckable(True)
            button.setMinimumWidth(76)
            self.code_language_group.addButton(button)
            self.code_language_buttons[key] = button
            lang_layout.addWidget(button)
            button.clicked.connect(lambda checked=False, language=key: self.set_code_language(language))
        ct.addWidget(code_label)
        ct.addWidget(self.code_toggle)
        ct.addWidget(self.code_language_panel)
        ct.addStretch(1)
        editor_layout.insertWidget(0, self.code_toolbar)

        content.addWidget(self.editor_panel, 1)
        root.addLayout(content, 1)
        self.setStatusBar(QStatusBar())
        self._set_toolbar_mode("write")

    def _connect_actions(self):
        self.new_write_btn.clicked.connect(lambda: self.new_document("write"))
        self.new_code_btn.clicked.connect(lambda: self.new_document("code"))
        self.open_btn.clicked.connect(self.open_file)
        self.save_btn.clicked.connect(self.save_file)
        self.history_btn.clicked.connect(self.show_timeline)
        self.keyboard_sound_btn.toggled.connect(self.set_keyboard_sound_enabled)
        self.nav_keyboard_sound.toggled.connect(self.set_keyboard_sound_enabled)
        self.keyboard_sound_action.toggled.connect(self.set_keyboard_sound_enabled)
        self.mouse_sound_btn.toggled.connect(self.set_mouse_sound_enabled)
        self.mouse_sound_action.toggled.connect(self.set_mouse_sound_enabled)
        self.settings_btn.clicked.connect(self.show_settings)
        self.nav_docs.clicked.connect(lambda: self.new_document("write"))
        self.nav_code.clicked.connect(lambda: self.new_document("code"))
        self.nav_history.clicked.connect(self.show_timeline)
        self.nav_recent.clicked.connect(self.show_recent)
        self.bold_btn.clicked.connect(lambda: self._format_text("bold"))
        self.italic_btn.clicked.connect(lambda: self._format_text("italic"))
        self.underline_btn.clicked.connect(lambda: self._format_text("underline"))
        self.color_btn.clicked.connect(self.choose_text_color)
        self.highlight_btn.clicked.connect(self.choose_highlight)
        self.align_left_btn.clicked.connect(lambda: self._set_alignment(Qt.AlignmentFlag.AlignLeft))
        self.align_center_btn.clicked.connect(lambda: self._set_alignment(Qt.AlignmentFlag.AlignHCenter))
        self.align_right_btn.clicked.connect(lambda: self._set_alignment(Qt.AlignmentFlag.AlignRight))
        self.bullet_btn.clicked.connect(self.insert_bullets)
        self.font_combo.currentFontChanged.connect(self.set_font_family)
        self.font_size_combo.currentTextChanged.connect(self.set_font_size)
        self.heading_combo.currentTextChanged.connect(self.set_heading)
        self.code_toggle.toggled.connect(self.toggle_code_tools)

    def _apply_theme(self):
        theme = self.settings.get("theme", "crayon")
        is_crayon = theme == "crayon"
        self.setProperty("crayonTheme", "true" if is_crayon else "false")
        for frame in (getattr(self, "top_panel", None), getattr(self, "side_panel", None), getattr(self, "editor_panel", None)):
            if frame is not None:
                frame.update()
        QApplication.instance().setStyleSheet(THEMES.get(theme, THEMES["crayon"]) + THEME_STATE_STYLES)
        self._apply_editor_font()
        for i in range(self.tab_widget.count()):
            self._apply_editor_palette(self.tab_widget.widget(i).editor)

    def _apply_editor_palette(self, editor):
        if not isinstance(editor, CodeEditor):
            return
        theme = self.settings.get("theme", "crayon")
        palettes = {
            "crayon": ("#fffefa", "#93a0a4"),
            "light": ("#f6f8fb", "#98a5b4"),
            "dark": ("#111925", "#73839a"),
            "cyber": ("#101a2d", "#6d91a8"),
        }
        editor.set_gutter_colors(*palettes.get(theme, palettes["crayon"]))

    def _animate_tab_in(self, widget):
        try:
            effect = QGraphicsOpacityEffect(widget)
            widget.setGraphicsEffect(effect)
            effect.setOpacity(0.0)
            animation = QPropertyAnimation(effect, b"opacity", widget)
            animation.setDuration(190)
            animation.setStartValue(0.0)
            animation.setEndValue(1.0)
            animation.setEasingCurve(QEasingCurve.Type.OutCubic)
            widget._tab_fade_animation = animation
            animation.start()
        except Exception:
            pass

    def _apply_editor_font(self):
        font = QFont(self.settings.get("editor_font", "Cascadia Code"), int(self.settings.get("editor_size", 12)))
        for i in range(self.tab_widget.count()):
            doc = self.tab_widget.widget(i)
            doc.editor.setFont(font)
            if isinstance(doc.editor, QPlainTextEdit):
                doc.editor.setTabStopDistance(doc.editor.fontMetrics().horizontalAdvance(" ") * 4)

    def _set_toolbar_mode(self, mode):
        self.rich_toolbar.setVisible(mode == "write")
        self.code_toolbar.setVisible(mode == "code")
        doc = self.current_doc() if hasattr(self, "tab_widget") else None
        if mode == "code" and doc:
            self.code_toggle.blockSignals(True)
            self.code_toggle.setChecked(bool(doc.code_enabled))
            self.code_toggle.setText("CODE: ON" if doc.code_enabled else "CODE: OFF")
            self.code_toggle.blockSignals(False)
            self.code_language_panel.setVisible(bool(doc.code_enabled))
            selected = doc.code_language
            for key, button in self.code_language_buttons.items():
                button.setChecked(key == selected)

    def current_doc(self) -> Optional[DocumentTab]:
        widget = self.tab_widget.currentWidget()
        return widget if isinstance(widget, DocumentTab) else None

    def _current_tab_changed(self, _index):
        doc = self.current_doc()
        self._set_toolbar_mode(doc.mode if doc else "write")
        self._update_all_tab_titles()
        self._update_status()

    def _apply_doc_settings(self, doc):
        if isinstance(doc.editor, QPlainTextEdit):
            doc.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        else:
            doc.editor.setLineWrapMode(QTextEdit.LineWrapMode.NoWrap)
        self._apply_editor_palette(doc.editor)

    def new_document(self, mode="write"):
        title = "Untitled"
        doc = DocumentTab(self.sound, mode, title)
        doc.changed.connect(lambda d=doc: self._doc_changed(d))
        index = self.tab_widget.addTab(doc, title)
        self.tab_widget.setCurrentIndex(index)
        self._animate_tab_in(doc)
        doc.editor.setFocus()
        self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Initial Creation")
        self._apply_doc_settings(doc)
        self._apply_editor_font()

    def _doc_changed(self, doc):
        index = self.tab_widget.indexOf(doc)
        if index >= 0:
            self._update_tab_title(index)
        if doc.snapshot_timer.isActive():
            pass
        else:
            # content-change signal is debounced by DocumentTab; this also catches manual/format changes.
            if not doc._restoring:
                self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Edit")
        if doc == self.current_doc():
            self._update_status()

    def _update_tab_title(self, index):
        doc = self.tab_widget.widget(index)
        if not isinstance(doc, DocumentTab):
            return
        name = Path(doc.file_path).name if doc.file_path else doc.title
        marker = "  ●" if doc.is_modified() else ""
        self.tab_widget.setTabText(index, name + marker)
        self.tab_widget.setTabToolTip(index, doc.file_path or "Chưa lưu")

    def _update_all_tab_titles(self):
        for i in range(self.tab_widget.count()):
            self._update_tab_title(i)

    def _editor_call(self, method):
        doc = self.current_doc()
        if doc:
            getattr(doc.editor, method)()

    def _read_text_file(self, path):
        raw = Path(path).read_bytes()
        encoding = "utf-8"
        if raw.startswith(b"\xef\xbb\xbf"):
            encoding = "utf-8-sig"
        elif raw.startswith(b"\xff\xfe"):
            encoding = "utf-16-le"
        elif raw.startswith(b"\xfe\xff"):
            encoding = "utf-16-be"
        for candidate in ([encoding] if encoding != "utf-8" else []) + ["utf-8", "cp1258", "cp1252", "latin-1"]:
            try:
                text = raw.decode(candidate)
                encoding = candidate
                break
            except UnicodeDecodeError:
                continue
        else:
            text = raw.decode("utf-8", errors="replace")
        line_ending = "CRLF" if b"\r\n" in raw else ("CR" if b"\r" in raw and b"\n" not in raw else "LF")
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        return text, encoding, line_ending

    def open_file(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Mở tệp", str(Path.home()), "Documents and Code (*.txt *.md *.py *.js *.json *.html *.htm *.css *.xml *.log *.ini *.csv *.docx);;All files (*.*)")
        for path in paths:
            try:
                suffix = Path(path).suffix.lower()
                if suffix == ".docx":
                    if not DOCX_AVAILABLE:
                        raise RuntimeError("Cần cài python-docx để mở tệp DOCX. Hãy chạy: pip install python-docx")
                    word = DocxDocument(path)
                    content = "\n".join(p.text for p in word.paragraphs)
                    mode = "write"
                    kind = "text"
                    encoding, ending = "utf-8", "LF"
                else:
                    content, encoding, ending = self._read_text_file(path)
                    mode = "code" if suffix in (".py", ".js", ".json", ".html", ".htm", ".css", ".xml") else "write"
                    kind = "text"
                doc = DocumentTab(self.sound, mode, Path(path).name)
                doc.document_id = str(uuid.uuid5(uuid.NAMESPACE_URL, str(Path(path).resolve())))
                doc.file_path = path
                doc.encoding = encoding
                doc.line_ending = ending
                if mode == "code":
                    doc.code_language = self._language_for_suffix(suffix)
                    doc.editor.highlighter.language = doc.code_language
                    doc.editor.highlighter._build_rules()
                    doc.editor.highlighter.rehighlight()
                doc.load_content(content, kind, False)
                doc.title = Path(path).name
                doc.editor.document().setModified(False)
                doc.changed.connect(lambda d=doc: self._doc_changed(d))
                idx = self.tab_widget.addTab(doc, Path(path).name)
                self.tab_widget.setCurrentIndex(idx)
                self._animate_tab_in(doc)
                self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Opened File")
                self._apply_doc_settings(doc)
            except Exception as exc:
                QMessageBox.critical(self, "Không thể mở tệp", f"{path}\n\n{exc}")
        self._apply_editor_font()
        self._update_status()

    def save_file(self):
        doc = self.current_doc()
        if not doc:
            return False
        if not doc.file_path:
            return self.save_as()
        return self._save_doc(doc, doc.file_path)

    def save_as(self):
        doc = self.current_doc()
        if not doc:
            return False
        default_name = Path(doc.file_path).name if doc.file_path else Path(doc.title).stem
        filters = [
            "All files (*.*)", "Plain text (*.txt)", "Word document (*.docx)",
            "Python source (*.py)", "JavaScript source (*.js)", "JSON (*.json)",
            "HTML (*.html)", "CSS (*.css)", "Markdown (*.md)",
        ]
        dialog = QFileDialog(self, "Lưu thành · Chọn định dạng tệp", str(Path.home() / default_name))
        dialog.setAcceptMode(QFileDialog.AcceptMode.AcceptSave)
        dialog.setFileMode(QFileDialog.FileMode.AnyFile)
        dialog.setNameFilters(filters)
        dialog.selectNameFilter("All files (*.*)")
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return False
        selected_files = dialog.selectedFiles()
        if not selected_files:
            return False
        path = selected_files[0]
        selected = dialog.selectedNameFilter()
        if not Path(path).suffix:
            path += {
                "Plain text (*.txt)": ".txt", "Word document (*.docx)": ".docx",
                "Python source (*.py)": ".py", "JavaScript source (*.js)": ".js",
                "JSON (*.json)": ".json", "HTML (*.html)": ".html",
                "CSS (*.css)": ".css", "Markdown (*.md)": ".md",
            }.get(selected, "")
        return self._save_doc(doc, path)

    @staticmethod
    def _language_for_suffix(suffix: str) -> str:
        return {
            ".py": "python", ".js": "javascript", ".json": "json",
            ".html": "html", ".htm": "html", ".xml": "html", ".css": "css",
        }.get(suffix.lower(), "python")

    def _save_doc(self, doc, path):
        try:
            suffix = Path(path).suffix.lower()
            if suffix == ".docx":
                if not DOCX_AVAILABLE:
                    raise RuntimeError("Cần cài python-docx để xuất DOCX. Hãy chạy: pip install python-docx")
                self._export_docx(doc, path)
            elif suffix in (".html", ".htm") and doc.mode == "write":
                Path(path).write_text(doc.editor.toHtml(), encoding="utf-8")
            else:
                text = doc.plain_text()
                ending = {"CRLF": "\r\n", "CR": "\r", "LF": "\n"}.get(doc.line_ending, "\n")
                text = text.replace("\n", ending)
                encoding = "utf-8" if doc.encoding == "utf-8-sig" else doc.encoding
                Path(path).write_bytes(text.encode(encoding, errors="replace"))
            doc.file_path = path
            doc.title = Path(path).name
            doc.editor.document().setModified(False)
            doc.last_saved_content = doc.stored_content()
            self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Saved")
            self._update_all_tab_titles()
            self._update_status()
            self.statusBar().showMessage(f"Đã lưu: {path}", 3500)
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi lưu tệp", str(exc))
            return False

    def _export_docx(self, doc, path):
        word = DocxDocument()
        if doc.mode != "write":
            for line in doc.plain_text().splitlines():
                p = word.add_paragraph()
                run = p.add_run(line)
                run.font.name = "Cascadia Code"
                run.font.size = DocxPt(10)
        else:
            cursor = QTextCursor(doc.editor.document())
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            while not cursor.atEnd():
                cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
                block_text = cursor.selectedText().replace("\u2029", "\n")
                block = cursor.block()
                p = word.add_paragraph()
                for i in range(block.text().__len__()):
                    cursor2 = QTextCursor(block)
                    cursor2.setPosition(block.position() + i)
                    cursor2.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
                    fmt = cursor2.charFormat()
                    r = p.add_run(block.text()[i])
                    r.bold = fmt.fontWeight() >= int(QFont.Weight.Bold)
                    r.italic = fmt.fontItalic()
                    r.underline = fmt.fontUnderline()
                cursor.movePosition(QTextCursor.MoveOperation.NextBlock)
        word.save(path)

    def save_all(self):
        for i in range(self.tab_widget.count()):
            doc = self.tab_widget.widget(i)
            if isinstance(doc, DocumentTab) and doc.is_modified():
                self.tab_widget.setCurrentIndex(i)
                if not self.save_file():
                    return

    def close_current_tab(self):
        index = self.tab_widget.currentIndex()
        if index >= 0:
            self.close_tab(index)

    def close_tab(self, index):
        doc = self.tab_widget.widget(index)
        if not isinstance(doc, DocumentTab):
            return
        if doc.is_modified():
            box = QMessageBox(self)
            box.setWindowTitle("Tài liệu chưa được lưu")
            box.setText(f"Lưu thay đổi của {Path(doc.file_path).name if doc.file_path else doc.title} trước khi đóng?")
            save = box.addButton("Lưu", QMessageBox.ButtonRole.AcceptRole)
            discard = box.addButton("Không lưu", QMessageBox.ButtonRole.DestructiveRole)
            cancel = box.addButton("Hủy", QMessageBox.ButtonRole.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked == cancel:
                return
            if clicked == save:
                self.tab_widget.setCurrentIndex(index)
                if not self.save_file():
                    return
        self.tab_widget.removeTab(index)
        doc.deleteLater()
        if self.tab_widget.count() == 0:
            self.new_document("write")
        self._update_status()

    def find_text(self):
        doc = self.current_doc()
        if not doc:
            return
        text, ok = QInputDialog.getText(self, "Tìm kiếm", "Nhập nội dung cần tìm:")
        if ok and text:
            cursor = doc.editor.textCursor()
            found = doc.editor.find(text)
            if not found:
                cursor.movePosition(QTextCursor.MoveOperation.Start)
                doc.editor.setTextCursor(cursor)
                if not doc.editor.find(text):
                    QMessageBox.information(self, "Tìm kiếm", "Không tìm thấy nội dung phù hợp.")

    def replace_text(self):
        doc = self.current_doc()
        if not doc:
            return
        find, ok = QInputDialog.getText(self, "Thay thế", "Tìm nội dung:")
        if not ok or not find:
            return
        replace, ok = QInputDialog.getText(self, "Thay thế", "Thay bằng:")
        if not ok:
            return
        text = doc.plain_text()
        updated = text.replace(find, replace)
        if updated != text:
            doc.editor.setPlainText(updated)
            if doc.mode == "write":
                # Keep the replacement predictable; rich formatting is not retained for Replace All.
                doc.editor.setFont(QFont(self.settings.get("editor_font", "Cascadia Code"), int(self.settings.get("editor_size", 12))))

    def go_to_line(self):
        doc = self.current_doc()
        if not doc:
            return
        line, ok = QInputDialog.getInt(self, "Go To Line", "Số dòng:", 1, 1, max(1, doc.plain_text().count("\n") + 1))
        if ok:
            cursor = doc.editor.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            cursor.movePosition(QTextCursor.MoveOperation.Down, QTextCursor.MoveMode.MoveAnchor, line - 1)
            doc.editor.setTextCursor(cursor)
            doc.editor.setFocus()

    def insert_datetime(self):
        doc = self.current_doc()
        if doc:
            doc.editor.insertPlainText(datetime.now().strftime("%H:%M %d/%m/%Y"))

    def _format_text(self, kind):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        cursor = doc.editor.textCursor()
        fmt = QTextCharFormat()
        current = cursor.charFormat()
        if kind == "bold":
            fmt.setFontWeight(QFont.Weight.Normal if current.fontWeight() >= int(QFont.Weight.Bold) else QFont.Weight.Bold)
        elif kind == "italic":
            fmt.setFontItalic(not current.fontItalic())
        elif kind == "underline":
            fmt.setFontUnderline(not current.fontUnderline())
        cursor.mergeCharFormat(fmt)
        doc.editor.mergeCurrentCharFormat(fmt)
        doc.editor.setFocus()

    def choose_font(self):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        font, ok = QFontDialog.getFont(doc.editor.currentFont(), self)
        if ok:
            doc.editor.setCurrentFont(font)

    def choose_text_color(self):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        color = QColorDialog.getColor(QColor("#e7ecf5"), self, "Màu chữ")
        if color.isValid():
            doc.editor.setTextColor(color)

    def choose_highlight(self):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        color = QColorDialog.getColor(QColor("#ffe08a"), self, "Màu đánh dấu")
        if color.isValid():
            doc.editor.setTextBackgroundColor(color)

    def _set_alignment(self, alignment):
        doc = self.current_doc()
        if doc and doc.mode == "write":
            doc.editor.setAlignment(alignment)

    def insert_bullets(self):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        cursor = doc.editor.textCursor()
        cursor.insertList(QTextListFormat.Style.ListDisc)

    def set_font_family(self, font):
        doc = self.current_doc()
        if doc and doc.mode == "write":
            doc.editor.setCurrentFont(font)

    def set_font_size(self, value):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        try:
            size = float(value)
            if 6 <= size <= 100:
                fmt = QTextCharFormat()
                fmt.setFontPointSize(size)
                doc.editor.mergeCurrentCharFormat(fmt)
        except ValueError:
            pass

    def set_heading(self, value):
        doc = self.current_doc()
        if not doc or doc.mode != "write":
            return
        cursor = doc.editor.textCursor()
        if value == "Normal":
            cursor.setBlockFormat(cursor.blockFormat())
            fmt = QTextCharFormat()
            fmt.setFontPointSize(11)
            fmt.setFontWeight(QFont.Weight.Normal)
            cursor.mergeCharFormat(fmt)
            return
        level = int(value[-1])
        block_fmt = cursor.blockFormat()
        block_fmt.setHeadingLevel(level)
        cursor.setBlockFormat(block_fmt)
        fmt = QTextCharFormat()
        fmt.setFontPointSize({1: 24, 2: 18, 3: 14}[level])
        fmt.setFontWeight(QFont.Weight.Bold)
        cursor.mergeCharFormat(fmt)

    def set_code_language(self, language):
        doc = self.current_doc()
        if not doc or doc.mode != "code":
            return
        lang = language if language in self.code_language_names else "python"
        doc.code_language = lang
        doc.code_enabled = True
        self.code_toggle.blockSignals(True)
        self.code_toggle.setChecked(True)
        self.code_toggle.setText("CODE: ON")
        self.code_toggle.blockSignals(False)
        self.code_language_panel.setVisible(True)
        for key, button in self.code_language_buttons.items():
            button.setChecked(key == lang)
        doc.editor.highlighter.language = lang
        doc.editor.highlighter._build_rules()
        doc.editor.highlighter.rehighlight()

    def toggle_code_tools(self, enabled):
        doc = self.current_doc()
        if not doc or doc.mode != "code":
            return
        doc.code_enabled = bool(enabled)
        self.code_toggle.setText("CODE: ON" if enabled else "CODE: OFF")
        self.code_language_panel.setVisible(bool(enabled))
        doc.editor.highlighter.language = doc.code_language if enabled else "plain"
        doc.editor.highlighter._build_rules()
        doc.editor.highlighter.rehighlight()
        self.statusBar().showMessage("Syntax highlighting: " + ("On" if enabled else "Off"), 1800)

    def zoom(self, delta):
        doc = self.current_doc()
        if not doc:
            return
        font = doc.editor.font()
        size = font.pointSize()
        if delta == 0:
            size = int(self.settings.get("editor_size", 12))
        else:
            size = max(7, min(48, size + delta))
        font.setPointSize(size)
        doc.editor.setFont(font)
        self._update_status()

    def show_timeline(self):
        doc = self.current_doc()
        if not doc:
            return
        # Save the visible state as a checkpoint before opening history.
        self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Timeline Checkpoint")
        dlg = TimelineDialog(doc, self.history, self.sound, self)
        dlg.exec()
        self._update_all_tab_titles()
        self._update_status()

    def _sync_keyboard_sound_controls(self, enabled: bool):
        label = "⌨  Sound to My Keyboard: ON" if enabled else "⌨  Sound to My Keyboard: OFF"
        for control in (self.keyboard_sound_btn, self.nav_keyboard_sound, self.keyboard_sound_action, self.tray_sound_action):
            control.blockSignals(True)
            control.setChecked(enabled)
            if isinstance(control, QPushButton):
                if control is self.nav_keyboard_sound:
                    control.setText("⌨   Sound to My Keyboard: " + ("ON" if enabled else "OFF"))
                else:
                    control.setText(label)
            control.blockSignals(False)

    def set_keyboard_sound_enabled(self, enabled: bool, persist: bool = True):
        enabled = bool(enabled)
        if enabled:
            if sys.platform != "win32":
                QMessageBox.warning(self, "Sound to My Keyboard", "Tính năng nghe bàn phím vật lý toàn hệ thống hiện hỗ trợ Windows 10/11.")
                enabled = False
            elif not MULTIMEDIA_AVAILABLE or not self.sound.clip_effects:
                self.keyboard_hook.stop()
                QMessageBox.warning(self, "Sound to My Keyboard", "Không tải được bộ âm thanh. Hãy kiểm tra assets/keyboard_sounds và PyQt6 Multimedia.")
                enabled = False
            elif not self.keyboard_hook.start():
                self.keyboard_hook.stop()
                QMessageBox.warning(self, "Sound to My Keyboard", self.keyboard_hook.error or "Không thể bật keyboard hook.")
                enabled = False
        else:
            self.keyboard_hook.stop()

        self.sound.reset_pressed_keys()
        if enabled and self.settings.get("keyboard_repeat_while_held", False):
            self.key_sound_repeat_timer.start()
        else:
            self.key_sound_repeat_timer.stop()
        self._sync_keyboard_sound_controls(enabled)
        self.settings.values["sound_to_my_keyboard"] = enabled
        if persist:
            self.settings.save()
        if hasattr(self, "statusBar"):
            self.statusBar().showMessage(
                "Sound to My Keyboard: " + ("ON" if enabled else "OFF"), 2200
            )
        if hasattr(self, "tray_icon"):
            keyboard_state = "ON" if enabled else "OFF"
            mouse_state = "ON" if self.settings.get("sound_to_my_mouse", False) else "OFF"
            self.tray_icon.setToolTip(f"CrayonNote · Keyboard: {keyboard_state} · Mouse: {mouse_state}")
        return enabled

    def _sync_mouse_sound_controls(self, enabled: bool):
        label = "🖱  Mouse Click Sound: ON" if enabled else "🖱  Mouse Click Sound: OFF"
        for control in (getattr(self, "mouse_sound_btn", None), getattr(self, "mouse_sound_action", None), getattr(self, "tray_mouse_action", None)):
            if control is None:
                continue
            control.blockSignals(True)
            control.setChecked(enabled)
            if isinstance(control, QPushButton):
                control.setText(label)
            control.blockSignals(False)

    def set_mouse_sound_enabled(self, enabled: bool, persist: bool = True):
        enabled = bool(enabled)
        if enabled:
            if sys.platform != "win32":
                QMessageBox.warning(self, "Mouse Click Sound", "Âm thanh chuột toàn hệ thống hiện hỗ trợ Windows 10/11.")
                enabled = False
            elif not MULTIMEDIA_AVAILABLE or not self.sound.mouse_effects:
                self.mouse_hook.stop()
                QMessageBox.warning(self, "Mouse Click Sound", "Không tải được bộ âm thanh chuột. Hãy kiểm tra assets/mouse_sounds và PyQt6 Multimedia.")
                enabled = False
            elif not self.mouse_hook.start():
                self.mouse_hook.stop()
                QMessageBox.warning(self, "Mouse Click Sound", self.mouse_hook.error or "Không thể cài mouse hook.")
                enabled = False
        else:
            self.mouse_hook.stop()
        self._sync_mouse_sound_controls(enabled)
        self.settings.values["sound_to_my_mouse"] = enabled
        if persist:
            self.settings.save()
        if hasattr(self, "statusBar"):
            self.statusBar().showMessage("Mouse Click Sound: " + ("ON" if enabled else "OFF"), 2200)
        if hasattr(self, "tray_icon"):
            self.tray_icon.setToolTip(
                f"CrayonNote · Keyboard: {'ON' if self.settings.get('sound_to_my_keyboard', False) else 'OFF'} · Mouse: {'ON' if enabled else 'OFF'}"
            )
        return enabled

    def _on_global_keyboard_event(self, key_code: str, is_down: bool):
        self.sound.handle_global_key(key_code, is_down)

    def _on_global_mouse_event(self, event_name: str):
        self.sound.handle_global_mouse(event_name)

    def show_settings(self):
        dlg = SettingsDialog(self.settings, self.sound, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.sound.update_volume(int(self.settings.get("sound_volume", 32)))
            self.sound.set_keyboard_style(str(self.settings.get("keyboard_sound_style", "creamy")))
            self.sound.set_mouse_style(str(self.settings.get("mouse_sound_pack", "normal")))
            self.set_keyboard_sound_enabled(bool(self.settings.get("sound_to_my_keyboard", False)))
            self.set_mouse_sound_enabled(bool(self.settings.get("sound_to_my_mouse", False)))
            self._apply_theme()
            self._apply_editor_font()
            for i in range(self.tab_widget.count()):
                self._apply_doc_settings(self.tab_widget.widget(i))
            self.statusBar().showMessage("Đã cập nhật cài đặt", 2500)

    def show_recent(self):
        session = read_json(SESSION_PATH, {})
        recent = session.get("recent_files", []) if isinstance(session, dict) else []
        if not recent:
            QMessageBox.information(self, "Gần đây", "Chưa có tệp gần đây.")
            return
        path, ok = QInputDialog.getItem(self, "Tệp gần đây", "Chọn tệp:", recent, 0, False)
        if ok and path:
            if Path(path).exists():
                self._open_path_direct(path)
            else:
                QMessageBox.warning(self, "Không tìm thấy", "Tệp này đã bị di chuyển hoặc xóa.")

    def _open_path_direct(self, path):
        try:
            suffix = Path(path).suffix.lower()
            if suffix == ".docx":
                if not DOCX_AVAILABLE:
                    raise RuntimeError("Cần cài python-docx để mở tệp DOCX.")
                word = DocxDocument(path)
                text, encoding, ending, mode = "\n".join(p.text for p in word.paragraphs), "utf-8", "LF", "write"
            else:
                text, encoding, ending = self._read_text_file(path)
                mode = "code" if suffix in (".py", ".js", ".json", ".html", ".htm", ".css", ".xml") else "write"
            doc = DocumentTab(self.sound, mode, Path(path).name)
            if mode == "code":
                doc.code_language = self._language_for_suffix(suffix)
                doc.editor.highlighter.language = doc.code_language
                doc.editor.highlighter._build_rules()
                doc.editor.highlighter.rehighlight()
            doc.file_path = path
            doc.document_id = str(uuid.uuid5(uuid.NAMESPACE_URL, str(Path(path).resolve())))
            doc.encoding, doc.line_ending = encoding, ending
            doc.load_content(text, "text", False)
            doc.changed.connect(lambda d=doc: self._doc_changed(d))
            self.tab_widget.setCurrentIndex(self.tab_widget.addTab(doc, Path(path).name))
            self._animate_tab_in(doc)
            self._apply_doc_settings(doc)
        except Exception as exc:
            QMessageBox.critical(self, "Không thể mở", str(exc))

    def print_document(self):
        doc = self.current_doc()
        if not doc:
            return
        if not PRINT_AVAILABLE:
            QMessageBox.information(self, "Print", "Mô-đun Qt Print Support chưa sẵn sàng trong môi trường này.")
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dialog = QPrintDialog(printer, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            doc.editor.document().print(printer)

    def open_data_folder(self):
        try:
            if sys.platform == "win32":
                os.startfile(str(DATA_DIR))
            else:
                from PyQt6.QtGui import QDesktopServices
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(DATA_DIR)))
        except Exception as exc:
            QMessageBox.warning(self, "Data Folder", str(exc))

    def _update_status(self):
        doc = self.current_doc()
        if not doc:
            self.statusBar().showMessage("Sẵn sàng")
            return
        cursor = doc.editor.textCursor()
        line = cursor.blockNumber() + 1
        col = cursor.positionInBlock() + 1
        mode = "TÀI LIỆU" if doc.mode == "write" else "CODE"
        status = f"{mode}     Dòng {line}  ·  Cột {col}     {len(doc.plain_text()):,} ký tự     {doc.encoding.upper()} / {doc.line_ending}     {'Chưa lưu' if doc.is_modified() else 'Đã lưu'}"
        self.statusBar().showMessage(status)

    def _save_session(self):
        # Preferences/window placement must persist even when document-session autosave is disabled.
        self._save_window_geometry()
        if not self.settings.get("autosave_session", True):
            return
        docs = []
        recent = []
        for i in range(self.tab_widget.count()):
            doc = self.tab_widget.widget(i)
            if isinstance(doc, DocumentTab):
                docs.append(doc.serialize())
                if doc.file_path:
                    recent.append(doc.file_path)
                # Debounced checkpoint: only when content differs from the latest DB record.
                if doc.snapshot_timer.isActive():
                    doc.snapshot_timer.stop()
                    self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Auto Checkpoint")
        data = {"tabs": docs, "active_tab": self.tab_widget.currentIndex(), "recent_files": list(dict.fromkeys(recent))[-15:]}
        try:
            write_json_atomic(SESSION_PATH, data)
        except Exception:
            pass

    def _restore_session(self):
        data = read_json(SESSION_PATH, {})
        tabs = data.get("tabs", []) if isinstance(data, dict) else []
        if not tabs:
            self.new_document("write")
            return
        for item in tabs:
            try:
                mode = item.get("mode", "write")
                doc = DocumentTab(self.sound, mode, item.get("title", "Untitled"))
                if mode == "code":
                    doc.code_enabled = bool(item.get("code_enabled", True))
                    doc.code_language = item.get("code_language", "python")
                    doc.editor.highlighter.language = doc.code_language if doc.code_enabled else "plain"
                    doc.editor.highlighter._build_rules()
                    doc.editor.highlighter.rehighlight()
                doc.document_id = item.get("document_id") or str(uuid.uuid4())
                doc.file_path = item.get("file_path")
                doc.encoding = item.get("encoding", "utf-8")
                doc.line_ending = item.get("line_ending", "LF")
                doc.load_content(item.get("content", ""), item.get("content_kind", "text"), item.get("modified", False))
                doc.editor.document().setModified(bool(item.get("modified", False)))
                cursor = doc.editor.textCursor()
                cursor.setPosition(min(int(item.get("cursor", 0)), len(doc.plain_text())))
                doc.editor.setTextCursor(cursor)
                doc.editor.verticalScrollBar().setValue(int(item.get("scroll", 0)))
                doc.changed.connect(lambda d=doc: self._doc_changed(d))
                index = self.tab_widget.addTab(doc, doc.title)
                self._apply_doc_settings(doc)
                latest = self.history.get_latest(doc.document_id)
                if latest is None:
                    self.history.add(doc.document_id, doc.stored_content(), doc.plain_text(), "Session Restore")
            except Exception:
                continue
        if self.tab_widget.count() == 0:
            self.new_document("write")
        active = max(0, min(int(data.get("active_tab", 0)), self.tab_widget.count() - 1))
        self.tab_widget.setCurrentIndex(active)
        self._update_all_tab_titles()
        self._apply_editor_font()

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            if url.isLocalFile():
                path = url.toLocalFile()
                if Path(path).is_file():
                    self._open_path_direct(path)
        event.acceptProposedAction()

    def _setup_system_tray(self):
        """Create a persistent Windows notification-area icon and its control menu."""
        self.tray_menu = QMenu(self)
        self.tray_open_action = QAction("Mở CrayonNote", self.tray_menu)
        self.tray_open_action.triggered.connect(self.restore_from_tray)
        self.tray_menu.addAction(self.tray_open_action)
        self.tray_menu.addSeparator()

        self.tray_sound_action = QAction("Sound to My Keyboard", self.tray_menu)
        self.tray_sound_action.setCheckable(True)
        self.tray_sound_action.toggled.connect(self.set_keyboard_sound_enabled)
        self.tray_menu.addAction(self.tray_sound_action)

        self.tray_mouse_action = QAction("Mouse Click Sound", self.tray_menu)
        self.tray_mouse_action.setCheckable(True)
        self.tray_mouse_action.toggled.connect(self.set_mouse_sound_enabled)
        self.tray_menu.addAction(self.tray_mouse_action)

        self.tray_settings_action = QAction("Cài đặt…", self.tray_menu)
        self.tray_settings_action.triggered.connect(self._show_settings_from_tray)
        self.tray_menu.addAction(self.tray_settings_action)
        self.tray_menu.addSeparator()

        self.tray_exit_action = QAction("Thoát hoàn toàn", self.tray_menu)
        self.tray_exit_action.triggered.connect(self.request_exit)
        self.tray_menu.addAction(self.tray_exit_action)

        self.tray_icon = QSystemTrayIcon(self.windowIcon(), self)
        self.tray_icon.setToolTip("CrayonNote · Keyboard & Mouse Sound")
        self.tray_icon.setContextMenu(self.tray_menu)
        self.tray_icon.activated.connect(self._on_tray_activated)
        self._tray_available = QSystemTrayIcon.isSystemTrayAvailable()
        self.tray_icon.show()

    def _on_tray_activated(self, reason):
        if reason in (
            QSystemTrayIcon.ActivationReason.Trigger,
            QSystemTrayIcon.ActivationReason.DoubleClick,
        ):
            self.restore_from_tray()

    def restore_from_tray(self):
        self.showNormal()
        self.show()
        self.raise_()
        self.activateWindow()

    def _show_settings_from_tray(self):
        self.restore_from_tray()
        self.show_settings()

    def request_exit(self):
        """Explicit Exit command: close for real (and ask about unsaved tabs)."""
        self._allow_exit = True
        self.close()

    def closeEvent(self, event):
        # Closing the window (X / Alt+F4) hides it to the notification area.
        # The keyboard hook and repeat timer deliberately remain active.
        if not self._allow_exit:
            self._save_window_geometry()
            self._save_session()
            if self._tray_available:
                self.hide()
                event.ignore()
                if not self._tray_notice_shown:
                    self.tray_icon.showMessage(
                        "CrayonNote vẫn đang chạy",
                        "Ứng dụng đã được thu nhỏ xuống khay hệ thống. Sound to My Keyboard vẫn hoạt động. "
                        "Nhấn đúp biểu tượng CrayonNote để mở lại; chọn ‘Thoát hoàn toàn’ để dừng.",
                        QSystemTrayIcon.MessageIcon.Information,
                        4500,
                    )
                    self._tray_notice_shown = True
            else:
                # Never leave the app invisibly running when Windows has no tray host.
                self.showMinimized()
                self.statusBar().showMessage(
                    "Không tìm thấy khay hệ thống; CrayonNote được thu nhỏ xuống thanh tác vụ.", 5000
                )
                event.ignore()
            return

        for i in range(self.tab_widget.count()):
            doc = self.tab_widget.widget(i)
            if isinstance(doc, DocumentTab) and doc.is_modified():
                self.tab_widget.setCurrentIndex(i)
                box = QMessageBox(self)
                box.setWindowTitle("Lưu thay đổi?")
                box.setText(f"Bạn có muốn lưu {doc.title} trước khi thoát không?")
                save = box.addButton("Lưu", QMessageBox.ButtonRole.AcceptRole)
                box.addButton("Không lưu", QMessageBox.ButtonRole.DestructiveRole)
                cancel = box.addButton("Hủy", QMessageBox.ButtonRole.RejectRole)
                box.exec()
                clicked = box.clickedButton()
                if clicked == cancel:
                    self._allow_exit = False
                    event.ignore()
                    return
                if clicked == save and not self.save_file():
                    self._allow_exit = False
                    event.ignore()
                    return
        self._save_window_geometry()
        self._save_session()
        self.session_timer.stop()
        self.key_sound_repeat_timer.stop()
        self.keyboard_hook.stop()
        self.mouse_hook.stop()
        self.sound.reset_pressed_keys()
        if hasattr(self, "tray_icon"):
            self.tray_icon.hide()
        event.accept()
        # quitOnLastWindowClosed is disabled so that hiding to tray is safe;
        # explicit Exit must therefore request application shutdown itself.
        QTimer.singleShot(0, QApplication.instance().quit)


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("CrayonNote")
    app.setQuitOnLastWindowClosed(False)
    app.setStyle("Fusion")
    start_in_background = "--background" in sys.argv[1:]

    # If CrayonNote was started by Windows, a manual launch of the EXE should
    # bring that existing tray process forward instead of creating duplicate hooks.
    if notify_existing_instance(show=not start_in_background):
        return 0

    instance_server = SingleInstanceServer(app)
    if not instance_server.listen():
        # Recover gracefully from an IPC endpoint left behind by a crashed process.
        QLocalServer.removeServer(SingleInstanceServer.SERVER_NAME)
        if not instance_server.listen():
            # If IPC remains unavailable, still allow the application to run.
            instance_server = None

    window = MainWindow()
    if instance_server is not None:
        instance_server.show_requested.connect(window.restore_from_tray)
    if start_in_background and window._tray_available:
        window.hide()
    elif start_in_background:
        window.showMinimized()
    else:
        window.show()
    return app.exec()


if __name__ == "__main__":
    main()
