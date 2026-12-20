import ctypes
import functools
import json
import os
import sys
import threading
import time
from collections import deque
from ctypes import wintypes
from datetime import date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pystray
import webview
from PIL import Image, ImageDraw
from pynput import keyboard

try:
    import clr  # noqa: F401
    clr.AddReference("System.Drawing")
    from System import Action
    from System.Drawing import Bitmap, Icon
except Exception:
    Action = Bitmap = Icon = None

APP_NAME = "Testcompt"
PORT = 48731
DATA_DIR = Path(os.environ.get("APPDATA") or str(Path.home())) / APP_NAME
STATE_FILE = DATA_DIR / "state.json"

HTML_PAGE = {{HTML_PAGE}}

user32 = ctypes.windll.user32
user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
user32.FindWindowW.restype = wintypes.HWND
user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
user32.GetWindowRect.restype = wintypes.BOOL
user32.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]
user32.GetCursorPos.restype = wintypes.BOOL
user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, wintypes.UINT]
user32.SetWindowPos.restype = wintypes.BOOL
user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
user32.GetAsyncKeyState.restype = ctypes.c_short

SWP_NOSIZE = 0x0001
SWP_NOZORDER = 0x0004
SWP_NOACTIVATE = 0x0010


def message_box(text):
    try:
        user32.MessageBoxW(0, text, APP_NAME, 0x40)
    except Exception:
        pass


def find_icon():
    bases = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        bases.append(Path(meipass))
    if getattr(sys, "frozen", False):
        bases.append(Path(sys.executable).resolve().parent)
    else:
        bases.append(Path(__file__).resolve().parent)
    bases.append(Path.cwd())
    for base in bases:
        candidate = base / "fichiers" / "icon.png"
        if candidate.is_file():
            return candidate
    return None


def safe(fn):
    @functools.wraps(fn)
    def wrapper(self, *args, **kwargs):
        try:
            return {"ok": True, "data": fn(self, *args, **kwargs)}
        except Exception as exc:
            return {"ok": False, "error": type(exc).__name__ + ": " + str(exc)}
    return wrapper


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path.startswith("/favicon"):
            self.send_response(204)
            self.end_headers()
            return
        body = HTML_PAGE.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format, *args):
        pass


def start_server():
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server


class Api:
    def __init__(self):
        self._window = None
        self._lock = threading.Lock()
        self._tray = None
        self._listener = None
        self._pressed = set()
        self._stamps = deque()
        self._paused = False
        self._on_top = True
        self._hidden = False
        self._dragging = False
        self._session = 0
        self._dirty = False
        self._finalized = False
        self._stop = threading.Event()
        self._icon_path = find_icon()
        self._data = self._load()

    # ---------- données ----------
    def _load(self):
        data = {"total": 0, "today": 0, "date": date.today().isoformat(), "x": None, "y": None}
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        if STATE_FILE.is_file():
            try:
                raw = json.loads(STATE_FILE.read_text(encoding="utf-8"))
                data["total"] = max(0, int(raw.get("total", 0)))
                data["today"] = max(0, int(raw.get("today", 0)))
                data["date"] = str(raw.get("date", data["date"]))
                data["x"] = raw.get("x")
                data["y"] = raw.get("y")
            except Exception:
                try:
                    os.replace(STATE_FILE, DATA_DIR / "state.corrupt.json")
                except Exception:
                    pass
        if data["date"] != date.today().isoformat():
            data["date"] = date.today().isoformat()
            data["today"] = 0
        return data

    def _roll(self):
        today = date.today().isoformat()
        if self._data["date"] != today:
            self._data["date"] = today
            self._data["today"] = 0
            self._session = 0
            self._dirty = True

    def _save(self):
        with self._lock:
            payload = dict(self._data)
            self._dirty = False
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        tmp = STATE_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, STATE_FILE)

    def _snapshot(self):
        now = time.time()
        with self._lock:
            self._roll()
            while self._stamps and now - self._stamps[0] > 60:
                self._stamps.popleft()
            return {
                "today": self._data["today"],
                "total": self._data["total"],
                "session": self._session,
                "per_min": len(self._stamps),
                "paused": self._paused,
                "on_top": self._on_top,
            }

    # ---------- clavier ----------
    def _on_press(self, key):
        try:
            with self._lock:
                if key in self._pressed:
                    return
                self._pressed.add(key)
                if self._paused:
                    return
                self._roll()
                self._data["today"] += 1
                self._data["total"] += 1
                self._session += 1
                self._stamps.append(time.time())
                self._dirty = True
        except Exception:
            pass

    def _on_release(self, key):
        try:
            with self._lock:
                self._pressed.discard(key)
        except Exception:
            pass

    def _saver_loop(self):
        while not self._stop.wait(5):
            try:
                if self._dirty:
                    self._save()
            except Exception:
                pass

    # ---------- déplacement de la fenêtre ----------
    def _drag_loop(self):
        try:
            hwnd = user32.FindWindowW(None, APP_NAME)
            if not hwnd:
                return
            rect = wintypes.RECT()
            start = wintypes.POINT()
            if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                return
            user32.GetCursorPos(ctypes.byref(start))
            x0, y0 = rect.left, rect.top
            flags = SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
            while user32.GetAsyncKeyState(0x01) & 0x8000:
                cur = wintypes.POINT()
                user32.GetCursorPos(ctypes.byref(cur))
                user32.SetWindowPos(hwnd, None, x0 + (cur.x - start.x), y0 + (cur.y - start.y), 0, 0, flags)
                time.sleep(0.008)
        except Exception:
            pass
        finally:
            self._dragging = False

    # ---------- démarrage ----------
    def _start(self):
        self._listener = keyboard.Listener(on_press=self._on_press, on_release=self._on_release)
        self._listener.daemon = True
        self._listener.start()
        threading.Thread(target=self._saver_loop, daemon=True).start()
        try:
            self._build_tray()
        except Exception:
            self._tray = None

    def _tray_image(self):
        if self._icon_path:
            try:
                return Image.open(self._icon_path).convert("RGBA").resize((64, 64))
            except Exception:
                pass
        img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        draw.ellipse((4, 4, 60, 60), fill=(34, 197, 94, 255))
        draw.rectangle((18, 24, 46, 40), fill=(11, 15, 20, 255))
        return img

    def _build_tray(self):
        menu = pystray.Menu(
            pystray.MenuItem("Afficher / Masquer", lambda icon, item: self._toggle_visible(), default=True),
            pystray.MenuItem("Pause / Reprendre", lambda icon, item: self._toggle_pause_impl()),
            pystray.MenuItem("Quitter", lambda icon, item: self._shutdown()),
        )
        self._tray = pystray.Icon(APP_NAME, self._tray_image(), APP_NAME, menu)
        self._tray.run_detached()

    def _on_shown(self):
        try:
            if self._icon_path and Bitmap is not None and self._window is not None:
                bmp = Bitmap(str(self._icon_path))
                ico = Icon.FromHandle(bmp.GetHicon())
                form = self._window.native

                def setter():
                    form.Icon = ico

                form.Invoke(Action(setter))
        except Exception:
            pass

    def _toggle_visible(self):
        try:
            if self._hidden:
                self._window.show()
                self._hidden = False
            else:
                self._window.hide()
                self._hidden = True
        except Exception:
            pass

    def _toggle_pause_impl(self):
        with self._lock:
            self._paused = not self._paused
            return self._paused

    def _remember_position(self):
        try:
            x = int(self._window.x)
            y = int(self._window.y)
            if x > -100 and y > -100:
                with self._lock:
                    self._data["x"] = x
                    self._data["y"] = y
                    self._dirty = True
        except Exception:
            pass

    def _shutdown(self):
        self._remember_position()
        self._finalize()
        try:
            self._window.destroy()
        except Exception:
            pass

    def _finalize(self):
        if self._finalized:
            return
        self._finalized = True
        self._stop.set()
        try:
            if self._listener:
                self._listener.stop()
        except Exception:
            pass
        try:
            if self._tray:
                self._tray.stop()
        except Exception:
            pass
        try:
            self._save()
        except Exception:
            pass

    # ---------- API exposée à l'interface ----------
    @safe
    def get_state(self):
        return self._snapshot()

    @safe
    def toggle_pause(self):
        self._toggle_pause_impl()
        return self._snapshot()

    @safe
    def start_drag(self):
        if self._dragging:
            return False
        self._dragging = True
        threading.Thread(target=self._drag_loop, daemon=True).start()
        return True

    @safe
    def reset(self, scope):
        with self._lock:
            self._roll()
            if scope == "today":
                self._data["total"] = max(0, self._data["total"] - self._data["today"])
                self._data["today"] = 0
                self._session = 0
            elif scope == "all":
                self._data["total"] = 0
                self._data["today"] = 0
                self._session = 0
            else:
                raise ValueError("Choix de remise à zéro inconnu")
            self._stamps.clear()
            self._dirty = True
        self._save()
        return self._snapshot()

    @safe
    def toggle_on_top(self):
        self._on_top = not self._on_top
        self._window.on_top = self._on_top
        return self._snapshot()

    @safe
    def hide_window(self):
        self._window.hide()
        self._hidden = True
        return True

    @safe
    def quit_app(self):
        threading.Thread(target=self._shutdown, daemon=True).start()
        return True

    @safe
    def get_info(self):
        return {"data_dir": str(DATA_DIR), "icon": str(self._icon_path) if self._icon_path else ""}


def main():
    try:
        start_server()
    except OSError:
        message_box("Testcompt est déjà en cours d'exécution (regarde la zone de notification).")
        return

    api = Api()
    api._start()

    options = {}
    x, y = api._data.get("x"), api._data.get("y")
    if isinstance(x, int) and isinstance(y, int) and x > -100 and y > -100:
        options["x"] = x
        options["y"] = y

    window = webview.create_window(
        APP_NAME,
        "http://127.0.0.1:%d/" % PORT,
        js_api=api,
        width=320,
        height=400,
        frameless=True,
        easy_drag=False,
        on_top=True,
        resizable=False,
        background_color="#0b0f14",
        text_select=False,
        **options
    )
    api._window = window
    window.events.shown += api._on_shown

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    webview.start(private_mode=False, storage_path=str(DATA_DIR / "webview"))

    api._remember_position()
    api._finalize()
    os._exit(0)


if __name__ == "__main__":
    main()