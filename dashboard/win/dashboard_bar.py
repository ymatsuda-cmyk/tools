"""
DashboardBar（Windows版）— Mac版（dashboard/mac）と同じ作り
ダッシュボードを専用のウインドウ（pywebview / WebView2）に埋め込み、画面の端から出し入れする。
動きは CopyTank と同じ：ふだんは画面の端に半透明のタブだけ。クリックするとダッシュボードが
タブごと滑り出て他の画面の上に重なり、マウスが離れると引っ込む（固定表示なら出したまま）。

操作:
  タブをクリック: 開く/閉じる   タブにマウスを 0.4 秒: 開く   タブを上下にドラッグ: 位置
  内側の縁を左右にドラッグ: 幅   Ctrl+Alt+D: 開く/閉じる
  タブを右クリック / タスクトレイ: メニュー（表示・固定表示・再読み込み・設定・終了）

必要なもの: Python 3.10 以降、pywebview（py -m pip install pywebview）、Edge WebView2 ランタイム（Windows 11 は標準）
pythonw.exe で起動する想定。設定・ログ・ダッシュボードの保存データは %LOCALAPPDATA%\\DashboardBar に置く。
"""
VERSION = "1.0.0"

import collections
import ctypes
import faulthandler
import json
import logging
import os
import sys
import threading
import time
import tkinter as tk
import urllib.parse
import winreg
from ctypes import wintypes as wt
from tkinter import messagebox, ttk

APP_NAME = "DashboardBar"
SCRIPT_PATH = os.path.abspath(__file__)
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), APP_NAME)
os.makedirs(DATA_DIR, exist_ok=True)
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
LOG_PATH = os.path.join(DATA_DIR, "dashboard_bar.log")
ICON_PATH = os.path.join(DATA_DIR, "dashboard_bar.ico")
STORAGE_DIR = os.path.join(DATA_DIR, "webview")      # localStorage・ログイン状態
WEB_TITLE = "DashboardBar Web"
TAB_TITLE = "DashboardBar Tab"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"

logging.basicConfig(filename=LOG_PATH, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s %(levelname)s %(threadName)s %(message)s")
log = logging.getLogger("bar")
try:
    _fault_log = open(LOG_PATH, "a", encoding="utf-8")
    faulthandler.enable(file=_fault_log)
except Exception:
    pass

# DPI の扱いは pywebview に任せる（同じプロセスの中なので、座標はどのスレッドでも揃う）

user32 = ctypes.WinDLL("user32", use_last_error=True)
shell32 = ctypes.WinDLL("shell32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
dwmapi = ctypes.WinDLL("dwmapi")
gdi32 = ctypes.WinDLL("gdi32")

LRESULT = ctypes.c_ssize_t


def _fn(dll, name, res, *args):
    f = getattr(dll, name)
    f.restype = res
    f.argtypes = list(args)
    return f


# ---------------- Win32 定義 ----------------
class RECT(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


class MONITORINFOEXW(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("rcMonitor", RECT), ("rcWork", RECT),
                ("dwFlags", wt.DWORD), ("szDevice", wt.WCHAR * 32)]


class APPBARDATA(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("hWnd", wt.HWND), ("uCallbackMessage", wt.UINT),
                ("uEdge", wt.UINT), ("rc", RECT), ("lParam", wt.LPARAM)]


class GUID(ctypes.Structure):
    _fields_ = [("Data1", wt.DWORD), ("Data2", wt.WORD), ("Data3", wt.WORD), ("Data4", wt.BYTE * 8)]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("hWnd", wt.HWND), ("uID", wt.UINT), ("uFlags", wt.UINT),
                ("uCallbackMessage", wt.UINT), ("hIcon", wt.HICON), ("szTip", wt.WCHAR * 128),
                ("dwState", wt.DWORD), ("dwStateMask", wt.DWORD), ("szInfo", wt.WCHAR * 256),
                ("uVersion", wt.UINT), ("szInfoTitle", wt.WCHAR * 64), ("dwInfoFlags", wt.DWORD),
                ("guidItem", GUID), ("hBalloonIcon", wt.HICON)]


WNDENUMPROC = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
MONITORENUMPROC = ctypes.WINFUNCTYPE(wt.BOOL, wt.HMONITOR, wt.HDC, ctypes.POINTER(RECT), wt.LPARAM)
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)

SHAppBarMessage = _fn(shell32, "SHAppBarMessage", ctypes.c_size_t, wt.DWORD, ctypes.POINTER(APPBARDATA))
Shell_NotifyIconW = _fn(shell32, "Shell_NotifyIconW", wt.BOOL, wt.DWORD, ctypes.POINTER(NOTIFYICONDATAW))
DragAcceptFiles = _fn(shell32, "DragAcceptFiles", None, wt.HWND, wt.BOOL)
DragQueryFileW = _fn(shell32, "DragQueryFileW", wt.UINT, wt.HANDLE, wt.UINT, wt.LPWSTR, wt.UINT)
DragFinish = _fn(shell32, "DragFinish", None, wt.HANDLE)

EnumWindows = _fn(user32, "EnumWindows", wt.BOOL, WNDENUMPROC, wt.LPARAM)
EnumDisplayMonitors = _fn(user32, "EnumDisplayMonitors", wt.BOOL, wt.HDC, ctypes.POINTER(RECT),
                          MONITORENUMPROC, wt.LPARAM)
GetMonitorInfoW = _fn(user32, "GetMonitorInfoW", wt.BOOL, wt.HMONITOR, ctypes.POINTER(MONITORINFOEXW))
GetClassNameW = _fn(user32, "GetClassNameW", ctypes.c_int, wt.HWND, wt.LPWSTR, ctypes.c_int)
GetWindowTextLengthW = _fn(user32, "GetWindowTextLengthW", ctypes.c_int, wt.HWND)
IsWindowVisible = _fn(user32, "IsWindowVisible", wt.BOOL, wt.HWND)
IsWindow = _fn(user32, "IsWindow", wt.BOOL, wt.HWND)
SetWindowPos = _fn(user32, "SetWindowPos", wt.BOOL, wt.HWND, wt.HWND,
                   ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.UINT)
ShowWindow = _fn(user32, "ShowWindow", wt.BOOL, wt.HWND, ctypes.c_int)
BeginDeferWindowPos = _fn(user32, "BeginDeferWindowPos", wt.HANDLE, ctypes.c_int)
DeferWindowPos = _fn(user32, "DeferWindowPos", wt.HANDLE, wt.HANDLE, wt.HWND, wt.HWND,
                     ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.UINT)
EndDeferWindowPos = _fn(user32, "EndDeferWindowPos", wt.BOOL, wt.HANDLE)
GetCursorPos = _fn(user32, "GetCursorPos", wt.BOOL, ctypes.POINTER(wt.POINT))
GetWindowRect = _fn(user32, "GetWindowRect", wt.BOOL, wt.HWND, ctypes.POINTER(RECT))
GetAncestor = _fn(user32, "GetAncestor", wt.HWND, wt.HWND, wt.UINT)
GetForegroundWindow = _fn(user32, "GetForegroundWindow", wt.HWND)
SetForegroundWindow = _fn(user32, "SetForegroundWindow", wt.BOOL, wt.HWND)
GetAsyncKeyState = _fn(user32, "GetAsyncKeyState", ctypes.c_short, ctypes.c_int)
RegisterWindowMessageW = _fn(user32, "RegisterWindowMessageW", wt.UINT, wt.LPCWSTR)
PostMessageW = _fn(user32, "PostMessageW", wt.BOOL, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)
FindWindowW = _fn(user32, "FindWindowW", wt.HWND, wt.LPCWSTR, wt.LPCWSTR)
SetWindowLongPtrW = _fn(user32, "SetWindowLongPtrW", ctypes.c_void_p, wt.HWND, ctypes.c_int, ctypes.c_void_p)
CallWindowProcW = _fn(user32, "CallWindowProcW", LRESULT, ctypes.c_void_p, wt.HWND, wt.UINT,
                      wt.WPARAM, wt.LPARAM)
LoadImageW = _fn(user32, "LoadImageW", wt.HANDLE, wt.HINSTANCE, wt.LPCWSTR, wt.UINT,
                 ctypes.c_int, ctypes.c_int, wt.UINT)
GetSystemMetrics = _fn(user32, "GetSystemMetrics", ctypes.c_int, ctypes.c_int)
SetWindowRgn = _fn(user32, "SetWindowRgn", ctypes.c_int, wt.HWND, wt.HRGN, wt.BOOL)
CreatePolygonRgn = _fn(gdi32, "CreatePolygonRgn", wt.HRGN, ctypes.POINTER(wt.POINT), ctypes.c_int, ctypes.c_int)
DwmGetWindowAttribute = _fn(dwmapi, "DwmGetWindowAttribute", ctypes.c_long,
                            wt.HWND, wt.DWORD, ctypes.c_void_p, wt.DWORD)
CreateMutexW = _fn(kernel32, "CreateMutexW", wt.HANDLE, ctypes.c_void_p, wt.BOOL, wt.LPCWSTR)
CloseHandle = _fn(kernel32, "CloseHandle", wt.BOOL, wt.HANDLE)

try:
    GetDpiForSystem = _fn(user32, "GetDpiForSystem", wt.UINT)
except AttributeError:
    GetDpiForSystem = lambda: 96  # noqa: E731

# 画面の書き換えに合わせてコマを進める（スライドを滑らかにするため）
DwmFlush = _fn(dwmapi, "DwmFlush", ctypes.c_long)
try:
    winmm = ctypes.WinDLL("winmm")
    timeBeginPeriod = _fn(winmm, "timeBeginPeriod", wt.UINT, wt.UINT)
    timeEndPeriod = _fn(winmm, "timeEndPeriod", wt.UINT, wt.UINT)
except (OSError, AttributeError):
    timeBeginPeriod = timeEndPeriod = lambda ms: 0  # noqa: E731

ABM_NEW, ABM_REMOVE, ABM_QUERYPOS, ABM_SETPOS = 0, 1, 2, 3
ABE_LEFT, ABE_RIGHT = 0, 2
ABN_POSCHANGED = 1
SWP_NOSIZE, SWP_NOZORDER, SWP_NOACTIVATE = 0x1, 0x4, 0x10
SW_HIDE, SW_SHOWNOACTIVATE = 0, 4
HWND_TOPMOST = wt.HWND(-1)
WM_CLOSE = 0x0010
WM_DROPFILES = 0x0233
WM_LBUTTONUP, WM_RBUTTONUP, WM_CONTEXTMENU = 0x0202, 0x0205, 0x007B
WM_APP = 0x8000
WM_APP_ACTIVATE = WM_APP + 1      # 二重起動時に既存側へ送る
WM_APP_TRAY = WM_APP + 2          # タスクトレイからの通知
NIN_BALLOONUSERCLICK = 0x0405
NIM_ADD, NIM_MODIFY, NIM_DELETE = 0, 1, 2
NIF_MESSAGE, NIF_ICON, NIF_TIP, NIF_INFO = 0x1, 0x2, 0x4, 0x10
NIIF_INFO = 0x1
GA_ROOT = 2
GWLP_WNDPROC = -4
DWMWA_EXTENDED_FRAME_BOUNDS = 9
ERROR_ALREADY_EXISTS = 183
IMAGE_ICON, LR_LOADFROMFILE = 1, 0x10
SM_CXSMICON = 49
VK_CONTROL, VK_MENU, VK_D = 0x11, 0x12, 0x44
SHELL_CLASSES = {"Progman", "WorkerW", "Shell_TrayWnd", "Shell_SecondaryTrayWnd"}


def _bezier(p0, p1, p2, p3, n=10):
    pts = []
    for i in range(1, n + 1):
        t = i / n
        u = 1 - t
        pts.append((u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
                    u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1]))
    return pts


def tab_outline(w, h, mirror=False):
    """角を丸めた台形（帯側が高く、外側が低い）の輪郭。mirror=True で左右反転（右端配置用）"""
    sx = w / 20.0
    c = min(20.0, h / 2.0)
    k = c / 20.0

    def P(x, y):
        return (x * sx, y)

    pts = [P(0, 0)]
    pts += _bezier(P(0, 0), P(4, 0), P(8, 3 * k), P(13, 7 * k))
    pts += _bezier(P(13, 7 * k), P(17, 10 * k), P(20, 14 * k), P(20, c))
    pts.append(P(20, h - c))
    pts += _bezier(P(20, h - c), P(20, h - 14 * k), P(17, h - 10 * k), P(13, h - 7 * k))
    pts += _bezier(P(13, h - 7 * k), P(8, h - 3 * k), P(4, h), P(0, h))
    if mirror:
        pts = [(w - x, y) for x, y in pts]
    return pts


def pythonw_path():
    exe = sys.executable
    if os.path.basename(exe).lower() == "python.exe":
        cand = os.path.join(os.path.dirname(exe), "pythonw.exe")
        if os.path.exists(cand):
            return cand
    return exe


def autostart_command():
    return f'"{pythonw_path()}" "{SCRIPT_PATH}"'


def get_autostart():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            winreg.QueryValueEx(k, APP_NAME)
            return True
    except OSError:
        return False


def set_autostart(on):
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if on:
            winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ, autostart_command())
        else:
            try:
                winreg.DeleteValue(k, APP_NAME)
            except FileNotFoundError:
                pass


def ensure_icon():
    """トレイ用アイコン（32x32）を生成。サイドバーを模した絵柄"""
    if os.path.exists(ICON_PATH):
        return ICON_PATH
    import struct
    n = 32
    px = bytearray()
    for y in range(n - 1, -1, -1):           # BMP は下から上
        for x in range(n):
            def rounded(x0, y0, x1, y1, r):
                if not (x0 <= x < x1 and y0 <= y < y1):
                    return False
                cx = min(max(x, x0 + r), x1 - 1 - r)
                cy = min(max(y, y0 + r), y1 - 1 - r)
                return (x - cx) ** 2 + (y - cy) ** 2 <= r * r + 0.5
            if rounded(1, 1, 31, 31, 6):
                if rounded(5, 6, 14, 26, 2):
                    b, g, r_, a = 0xC7, 0xD1, 0xD3, 255     # パネル（明るいグレー）
                elif 14 <= x < 16 and 12 <= y < 20:
                    b, g, r_, a = 0xC7, 0xD1, 0xD3, 255     # つまみ
                else:
                    b, g, r_, a = 0x5E, 0x6F, 0x2F, 255     # 背景（深緑）
            else:
                b, g, r_, a = 0, 0, 0, 0
            px += bytes((b, g, r_, a))
    mask = bytes(n * 4)
    bih = struct.pack("<IiiHHIIiiII", 40, n, n * 2, 1, 32, 0, len(px) + len(mask), 0, 0, 0, 0)
    data = bih + bytes(px) + mask
    header = struct.pack("<HHH", 0, 1, 1) + struct.pack("<BBBBHHII", n, n, 0, 0, 1, 32, len(data), 22)
    with open(ICON_PATH, "wb") as f:
        f.write(header + data)
    return ICON_PATH


# ---- このアプリで追加で使うもの ----
GetWindowLongPtrW = _fn(user32, "GetWindowLongPtrW", ctypes.c_void_p, wt.HWND, ctypes.c_int)
try:
    GetDpiForWindow = _fn(user32, "GetDpiForWindow", wt.UINT, wt.HWND)
except AttributeError:
    GetDpiForWindow = lambda h: 96  # noqa: E731
MonitorFromPoint = _fn(user32, "MonitorFromPoint", wt.HMONITOR, wt.POINT, wt.DWORD)
GWL_EXSTYLE = -20
WS_EX_TOOLWINDOW, WS_EX_APPWINDOW = 0x80, 0x40000
SWP_NOMOVE, SWP_FRAMECHANGED = 0x2, 0x20
SWP_SHOWWINDOW, SWP_HIDEWINDOW, SWP_ASYNCWINDOWPOS = 0x40, 0x80, 0x4000
GA_ROOTOWNER = 3
MONITOR_DEFAULTTONEAREST = 2
VK_LBUTTON, VK_RBUTTON = 0x01, 0x02

# ---------------- 設定 ----------------
DEFAULTS = {
    "Url": "https://ymatsuda-cmyk.github.io/tools/dashboard/",
    "Side": "left",              # left / right
    "Width": 380,                # DIP（表示倍率 100% のときのピクセル）
    "EdgeMode": "tab",           # tab（タブを常に表示） / direct（端に置いたらすぐ開く） / off
    "HoverOpen": True,           # タブにマウスを乗せたら開く
    "EdgeDelay": 0.25,           # 端に置いてから開くまで（秒）
    "TabPosition": 0.5,          # タブの縦位置（0 = 上端、1 = 下端）
    "TabOpacity": 0.5,
    "Pinned": False,             # マウスが離れても閉じない
    "LastShown": False,
}
MIN_WIDTH, MAX_WIDTH = 240, 900
TAB_W, TAB_H = 18, 70            # DIP（Mac 版と同じ大きさ）
TAB_COLOR, TAB_TEXT, TAB_TEXT_HOVER = "#D8D6CF", "#8A877E", "#2F6F5E"
HANDLE_W = 5                     # 幅を変えるつまみ（透明）
SLIDE_IN, SLIDE_OUT = 0.18, 0.15  # 秒（Mac 版と同じ）


def load_settings():
    s = dict(DEFAULTS)
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            s.update(json.load(f))
    except FileNotFoundError:
        pass
    except Exception as e:
        log.warning("settings.json の読込に失敗: %s", e)
    s["Width"] = max(MIN_WIDTH, min(MAX_WIDTH, int(s["Width"])))
    if s["Side"] not in ("left", "right"):
        s["Side"] = "left"
    if s["EdgeMode"] not in ("tab", "direct", "off"):
        s["EdgeMode"] = "tab"
    return s


def save_settings(s):
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(s, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning("settings.json の保存に失敗: %s", e)


def sidebar_url(url):
    """?sidebar=1 を付ける（ダッシュボード側でスクロールバーを隠す合図）"""
    parts = urllib.parse.urlsplit((url or DEFAULTS["Url"]).strip() or DEFAULTS["Url"])
    q = [(k, v) for k, v in urllib.parse.parse_qsl(parts.query, keep_blank_values=True) if k != "sidebar"]
    q.append(("sidebar", "1"))
    return urllib.parse.urlunsplit(parts._replace(query=urllib.parse.urlencode(q)))


def rect_of(hwnd):
    r = RECT()
    GetWindowRect(hwnd, ctypes.byref(r))
    return r


def monitor_at(x, y):
    """その点があるモニター（無ければ一番近いモニター）の {rect, work}"""
    hmon = MonitorFromPoint(wt.POINT(x, y), MONITOR_DEFAULTTONEAREST)
    mi = MONITORINFOEXW()
    mi.cbSize = ctypes.sizeof(MONITORINFOEXW)
    GetMonitorInfoW(hmon, ctypes.byref(mi))
    return {"rect": RECT(mi.rcMonitor.left, mi.rcMonitor.top, mi.rcMonitor.right, mi.rcMonitor.bottom),
            "work": RECT(mi.rcWork.left, mi.rcWork.top, mi.rcWork.right, mi.rcWork.bottom)}


def cursor():
    p = wt.POINT()
    GetCursorPos(ctypes.byref(p))
    return p


def inside(p, r, pad=0):
    return r.left - pad <= p.x < r.right + pad and r.top - pad <= p.y < r.bottom + pad


def mouse_down():
    return bool(GetAsyncKeyState(VK_LBUTTON) & 0x8000 or GetAsyncKeyState(VK_RBUTTON) & 0x8000)


# ---------------- ダッシュボードから呼べる関数（window.pywebview.api.*） ----------------
class Api:
    """属性は _ 始まりにする（pywebview は公開属性の中身までページに見せるため）"""
    ALLOWED_SCHEMES = ("dashrun", "mailto", "tel")

    def __init__(self, bar):
        self._bar = bar

    def open_external(self, url):
        """dashrun:// など、Windows に登録されたアプリへ渡すリンクを開く"""
        try:
            scheme = urllib.parse.urlsplit(str(url)).scheme.lower()
            if scheme not in self.ALLOWED_SCHEMES:
                log.warning("open_external: 許可していないスキーム %s", scheme)
                return False
            os.startfile(str(url))
            return True
        except Exception:
            log.exception("open_external")
            return False

    def hide(self):
        self._bar.post(self._bar.hide)
        return True


# ---------------- 本体 ----------------
class DashboardBar:
    def __init__(self, mutex):
        self.mutex = mutex
        self.s = load_settings()
        self.events = collections.deque()     # 別スレッドから tk のスレッドへ渡す処理
        self.window = None                    # pywebview のウインドウ
        self.web = None                       # その HWND
        self.root = None
        self.closing = False

        self.shown = False
        self.animating = False
        self.opened_by_edge = False
        self.entered = False
        self.fg_seen = False
        self.left_since = None
        self.hover_since = None
        self.edge_since = None
        self.side_left = self.s["Side"] != "right"
        self.frame = None                     # 表示中のダッシュボードの位置 (x, y, w, h)
        self.tab_y = None

        self.tab_down = False
        self.tab_moved = False
        self.tab_drag = (0, 0)
        self.tab_hover = False
        self.resizing = False
        self.resize_start = (0, 0)
        self.hotkey_prev = False
        self.settings_win = None
        self.tray_added = False

    # ================= 起動（メインスレッド：pywebview） =================
    def run(self):
        import webview
        webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
        try:
            webview.settings["ALLOW_DOWNLOADS"] = True
        except Exception:
            pass
        self.window = webview.create_window(
            WEB_TITLE, sidebar_url(self.s["Url"]), js_api=Api(self),
            x=0, y=0, width=self.s["Width"], height=600,
            frameless=True, easy_drag=False, on_top=True, resizable=False,
            background_color="#111111", text_select=True)
        self.window.events.closed += lambda: self.post(self.quit_from_web)
        self.loaded = threading.Event()
        self.window.events.loaded += lambda: self.loaded.set()
        os.makedirs(STORAGE_DIR, exist_ok=True)
        webview.start(self.ui_thread, gui="edgechromium", private_mode=False, storage_path=STORAGE_DIR)
        log.info("webview loop ended")

    def post(self, fn):
        self.events.append(fn)

    # ================= タブ・トレイ・監視（tk のスレッド） =================
    def ui_thread(self):
        threading.current_thread().name = "ui"
        try:
            self._build_ui()
            self.web = self._find_web_window()
            if not self.web:
                log.error("ダッシュボードのウインドウが見つかりません")
                self.quit()
                return
            # ページを読み込み終えてから隠す（読み込み前に隠すと中身が描かれないことがある）
            if not self.loaded.wait(30):
                log.warning("ダッシュボードの読み込み完了を待ちきれませんでした")
            self._prepare_web_window()
            log.info("start v%s, web hwnd=%s, scale=%.2f", VERSION, self.web, self.scale)
            if self.s["LastShown"]:
                self.root.after(600, lambda: self.show(by_edge=False, activate=False))
            self.root.after(50, self.tick)
            self.root.mainloop()
        except Exception:
            log.exception("ui_thread")
        finally:
            self.cleanup()
            try:
                if self.window:
                    self.window.destroy()
            except Exception:
                pass

    def _find_web_window(self):
        t0 = time.time()
        while time.time() - t0 < 30:
            h = FindWindowW(None, WEB_TITLE)
            if h:
                return h
            time.sleep(0.1)
        return None

    def _prepare_web_window(self):
        # 表示・非表示は pywebview に任せる（WebView2 が描画を止めたり再開したりするため）
        self.window.hide()
        # タスクバー・Alt+Tab に出さない
        ex = GetWindowLongPtrW(self.web, GWL_EXSTYLE) or 0
        ex = (ex | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW
        SetWindowLongPtrW(self.web, GWL_EXSTYLE, ctypes.c_void_p(ex))

    def _build_ui(self):
        self.scale = 1.0
        root = self.root = tk.Tk()
        root.withdraw()
        root.title(TAB_TITLE)
        root.overrideredirect(True)
        root.attributes("-topmost", True)
        root.attributes("-alpha", float(self.s["TabOpacity"]))
        root.configure(bg=TAB_COLOR, cursor="hand2")
        tw, th = self.px(TAB_W), self.px(TAB_H)
        self.tab_canvas = tk.Canvas(root, width=tw, height=th, bg=TAB_COLOR, highlightthickness=0, cursor="hand2")
        self.tab_canvas.pack(fill="both", expand=True)
        self.tab_text = self.tab_canvas.create_text(0, th // 2, text="Dashboard", fill=TAB_TEXT,
                                                    font=("Segoe UI Semibold", 7))
        for w in (root, self.tab_canvas):
            w.bind("<Enter>", lambda e: self._set_tab_hover(True))
            w.bind("<Leave>", lambda e: self._set_tab_hover(False))
            w.bind("<ButtonPress-1>", self.on_tab_press)
            w.bind("<B1-Motion>", self.on_tab_motion)
            w.bind("<ButtonRelease-1>", self.on_tab_release)
            w.bind("<Button-3>", lambda e: self.show_menu(e.x_root, e.y_root))
        root.report_callback_exception = lambda *a: log.error("tk", exc_info=a)

        # 幅を変えるつまみ：内側の縁に重ねる透明な細いウインドウ
        h = self.handle = tk.Toplevel(root)
        h.withdraw()
        h.overrideredirect(True)
        h.attributes("-topmost", True)
        h.attributes("-alpha", 0.02)          # 見えないが、マウスは受け取る
        h.configure(bg="black", cursor="sb_h_double_arrow")
        h.bind("<ButtonPress-1>", self.on_handle_press)
        h.bind("<B1-Motion>", self.on_handle_motion)
        h.bind("<ButtonRelease-1>", self.on_handle_release)

        self.menu = tk.Menu(root, tearoff=0, postcommand=self._update_menu)
        self.menu.add_command(label="ダッシュボードを表示", command=self.toggle)
        self.pin_var = tk.BooleanVar(value=bool(self.s["Pinned"]))
        self.menu.add_checkbutton(label="固定表示（マウスが離れても閉じない）", variable=self.pin_var,
                                  command=lambda: self.set_pinned(self.pin_var.get()))
        self.menu.add_command(label="再読み込み", command=self.reload)
        self.menu.add_separator()
        self.menu.add_command(label="設定…", command=self.open_settings)
        self.menu.add_command(label="ログと設定のフォルダを開く", command=lambda: os.startfile(DATA_DIR))
        self.menu.add_separator()
        self.menu.add_command(label="DashboardBar を終了", command=self.quit)

        # 一度だけ画面の外で表示して、外側のウインドウ（HWND）を作らせてから取る
        for w in (root, self.handle):
            w.geometry("+-20000+-20000")
            w.deiconify()
            w.update_idletasks()
        root.update()
        self.tab_hwnd = GetAncestor(root.winfo_id(), GA_ROOT)
        self.handle_hwnd = GetAncestor(self.handle.winfo_id(), GA_ROOT)
        self.handle.withdraw()
        root.withdraw()
        self.scale = (GetDpiForWindow(self.tab_hwnd) or 96) / 96.0
        root.geometry(f"{self.px(TAB_W)}x{self.px(TAB_H)}")
        self.tab_canvas.configure(width=self.px(TAB_W), height=self.px(TAB_H))
        self._wndproc_ref = WNDPROC(self._wndproc)
        self._old_proc = SetWindowLongPtrW(self.tab_hwnd, GWLP_WNDPROC,
                                           ctypes.cast(self._wndproc_ref, ctypes.c_void_p))
        self._shape_tab()
        self.tray_add()

    def px(self, dip):
        return int(round(dip * self.scale))

    # ================= Win32 メッセージ（トレイ・二重起動） =================
    def _wndproc(self, hwnd, msg, wp, lp):
        try:
            if msg == WM_APP_TRAY:
                ev = lp & 0xFFFF
                if ev == WM_LBUTTONUP:
                    self.post(self.toggle)
                elif ev in (WM_RBUTTONUP, WM_CONTEXTMENU):
                    self.post(self.show_menu_at_cursor)
                return 0
            if msg == WM_APP_ACTIVATE:
                self.post(lambda: self.show(by_edge=False, activate=True))
                return 0
        except Exception:
            log.exception("wndproc")
        return CallWindowProcW(self._old_proc, hwnd, msg, wp, lp)

    def _nid(self):
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self.tab_hwnd
        nid.uID = 1
        return nid

    def tray_add(self):
        try:
            size = GetSystemMetrics(SM_CXSMICON) or 16
            self.hicon = LoadImageW(None, ensure_icon(), IMAGE_ICON, size, size, LR_LOADFROMFILE)
            nid = self._nid()
            nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
            nid.uCallbackMessage = WM_APP_TRAY
            nid.hIcon = self.hicon
            nid.szTip = f"{APP_NAME} v{VERSION}"
            self.tray_added = bool(Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid)))
        except Exception:
            log.exception("tray_add")

    def tray_remove(self):
        if self.tray_added:
            Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self._nid()))
            self.tray_added = False

    def _update_menu(self):
        self.menu.entryconfigure(0, label=("ダッシュボードを隠す" if self.shown else "ダッシュボードを表示")
                                 + "（Ctrl+Alt+D）")
        self.pin_var.set(bool(self.s["Pinned"]))

    def show_menu(self, x, y):
        try:
            self.menu.tk_popup(x, y)
        finally:
            self.menu.grab_release()

    def show_menu_at_cursor(self):
        p = cursor()
        SetForegroundWindow(self.tab_hwnd)    # メニュー外クリックで閉じるために必要
        self.show_menu(p.x, p.y)

    # ================= タブ =================
    def _shape_tab(self):
        """角を丸めた台形に切り抜き、文字を端の側に縦書きで置く（Mac 版と同じ向き）"""
        tw, th = self.px(TAB_W), self.px(TAB_H)
        pts = [(round(x), round(y)) for x, y in tab_outline(tw, th, mirror=not self.side_left)]
        arr = (wt.POINT * len(pts))(*[wt.POINT(a, b) for a, b in pts])
        SetWindowRgn(self.tab_hwnd, CreatePolygonRgn(arr, len(pts), 2), True)
        # 左端のタブは上から下へ、右端のタブは下から上へ読む向き
        x = self.px(7) if self.side_left else tw - self.px(7)
        self.tab_canvas.coords(self.tab_text, x, th // 2)
        self.tab_canvas.itemconfigure(self.tab_text, angle=270 if self.side_left else 90)

    def _set_tab_hover(self, on):
        self.tab_hover = on
        self._refresh_tab_alpha()

    def _refresh_tab_alpha(self):
        active = self.tab_hover or self.tab_down
        self.root.attributes("-alpha", 1.0 if active else float(self.s["TabOpacity"]))
        self.tab_canvas.itemconfigure(self.tab_text, fill=TAB_TEXT_HOVER if active else TAB_TEXT)

    def apply_tab_opacity(self, v):
        self.s["TabOpacity"] = round(float(v), 2)
        save_settings(self.s)
        self._refresh_tab_alpha()

    def _tab_monitor(self):
        """タブを出しておくモニター（メインモニター）"""
        return monitor_at(0, 0)

    def edge_tab_pos(self):
        """閉じているときのタブの位置（画面の端）"""
        m = self._tab_monitor()
        r, w = m["rect"], m["work"]
        tw, th = self.px(TAB_W), self.px(TAB_H)
        margin = self.px(8)
        span = max(0, (w.bottom - w.top) - th - margin * 2)
        y = w.top + margin + int(span * max(0.0, min(1.0, float(self.s["TabPosition"]))))
        x = r.left if self.side_left else r.right - tw
        return x, y

    def attached_tab_pos(self, frame):
        """開いているときのタブの位置（ダッシュボードの外側の縁）"""
        x, y, w, h = frame
        tw, th = self.px(TAB_W), self.px(TAB_H)
        margin = self.px(8)
        ty = self.tab_y if self.tab_y is not None else y + (h - th) // 2
        ty = min(max(ty, y + margin), y + h - th - margin)
        tx = x + w if self.side_left else x - tw
        return tx, ty

    def place_tab(self, x, y):
        self.tab_y = y
        if not IsWindowVisible(self.tab_hwnd):
            self.root.deiconify()
        SetWindowPos(self.tab_hwnd, HWND_TOPMOST, x, y, self.px(TAB_W), self.px(TAB_H),
                     SWP_NOACTIVATE | SWP_SHOWWINDOW)

    def hide_tab(self):
        if IsWindowVisible(self.tab_hwnd):
            self.root.withdraw()

    def on_tab_press(self, e):
        self.tab_down = True
        self.tab_moved = False
        r = rect_of(self.tab_hwnd)
        self.tab_drag = (e.y_root, r.top)
        self.hover_since = None
        self._refresh_tab_alpha()

    def on_tab_motion(self, e):
        if not self.tab_down:
            return
        dy = e.y_root - self.tab_drag[0]
        if not self.tab_moved and abs(dy) < 4:
            return
        self.tab_moved = True
        r = rect_of(self.tab_hwnd)
        if self.shown and self.frame:
            x, y, w, h = self.frame
            lo, hi = y + self.px(8), y + h - self.px(TAB_H) - self.px(8)
        else:
            wk = self._tab_monitor()["work"]
            lo, hi = wk.top + self.px(8), wk.bottom - self.px(TAB_H) - self.px(8)
        self.place_tab(r.left, int(min(max(self.tab_drag[1] + dy, lo), hi)))

    def on_tab_release(self, e):
        if not self.tab_down:
            return
        self.tab_down = False
        if self.tab_moved:
            self._save_tab_position()
        elif self.shown:
            self.hide()
        else:
            self.show(by_edge=True, activate=False)
        self._refresh_tab_alpha()

    def _save_tab_position(self):
        wk = self._tab_monitor()["work"]
        margin = self.px(8)
        span = max(1, (wk.bottom - wk.top) - self.px(TAB_H) - margin * 2)
        self.s["TabPosition"] = round(max(0.0, min(1.0, (rect_of(self.tab_hwnd).top - wk.top - margin) / span)), 3)
        save_settings(self.s)

    # ================= 表示・非表示（CopyTank と同じ動き） =================
    def target_frame(self):
        p = cursor()
        wk = monitor_at(p.x, p.y)["work"]
        w = min(self.px(self.s["Width"]), int((wk.right - wk.left) * 0.9))
        x = wk.left if self.side_left else wk.right - w
        return (x, wk.top, w, wk.bottom - wk.top)

    def toggle(self):
        if self.shown:
            self.hide()
        else:
            self.show(by_edge=False, activate=True)

    def show(self, by_edge, activate=False):
        if self.shown or self.animating or not self.web:
            return
        frame = self.target_frame()
        x, y, w, h = frame
        off = x - w if self.side_left else x + w
        self.shown = True
        self.opened_by_edge = by_edge
        self.entered = False
        self.fg_seen = False
        self.left_since = None
        self.hover_since = None
        self.frame = frame
        self.handle.withdraw()
        # 画面の外に置いてから表示し、スライドさせる
        SetWindowPos(self.web, HWND_TOPMOST, off, y, w, h, SWP_NOACTIVATE)
        self.window.show()
        SetWindowPos(self.web, HWND_TOPMOST, off, y, w, h, SWP_NOACTIVATE)
        log.info("show frame=%s", frame)
        if self.s["EdgeMode"] != "tab":
            self.hide_tab()
        self._slide(off, x, SLIDE_IN, opening=True)
        self._place_handle()
        if activate:
            SetForegroundWindow(self.web)
        self._remember_shown(True)

    def hide(self, animated=True):
        if not self.shown or self.animating:
            return
        x, y, w, h = self.frame
        off = x - w if self.side_left else x + w
        self.handle.withdraw()
        if animated:
            self._slide(x, off, SLIDE_OUT, opening=False)
        self.window.hide()
        self.shown = False
        self.edge_since = None
        self.hover_since = None
        if self.s["EdgeMode"] == "tab":
            self.place_tab(*self.edge_tab_pos())
        self._remember_shown(False)

    def _remember_shown(self, on):
        if self.s["LastShown"] != on:
            self.s["LastShown"] = on
            save_settings(self.s)

    def _slide(self, frm, to, dur, opening):
        """画面の書き換え（垂直同期）に合わせて 1 コマずつ動かす。タブも一緒に動く"""
        x0, y, w, h = self.frame
        tab_mode = self.s["EdgeMode"] == "tab"
        if tab_mode:
            # 閉じているときの端の高さと、ダッシュボードの縁での高さの間を一緒に動かす
            _, ey = self.edge_tab_pos()
            _, ay = self.attached_tab_pos(self.frame)
        self.animating = True
        timeBeginPeriod(1)
        try:
            t0 = time.perf_counter()
            while True:
                t = min(1.0, (time.perf_counter() - t0) / dur)
                e = 1 - (1 - t) ** 3 if opening else t ** 2.4      # 出るときは減速、引っ込むときは加速
                cx = int(round(frm + (to - frm) * e))
                SetWindowPos(self.web, None, cx, y, 0, 0,
                             SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS)
                if tab_mode:
                    # タブはダッシュボードの外側の縁にくっついたまま動く
                    tx = cx + w if self.side_left else cx - self.px(TAB_W)
                    if opening:
                        ty = int(round(ey + (ay - ey) * e))
                    else:
                        ty = int(round(ay + (ey - ay) * e))
                    SetWindowPos(self.tab_hwnd, HWND_TOPMOST, tx, ty, 0, 0, SWP_NOSIZE | SWP_NOACTIVATE)
                if t >= 1.0:
                    break
                if DwmFlush() != 0:
                    time.sleep(0.008)
        except Exception:
            log.exception("slide")
        finally:
            timeEndPeriod(1)
            self.animating = False
        if tab_mode and opening:
            self.place_tab(*self.attached_tab_pos(self.frame))

    # ================= 幅の変更（内側の縁のつまみ） =================
    def _place_handle(self):
        if not self.shown or not self.frame:
            return
        x, y, w, h = self.frame
        hw = self.px(HANDLE_W)
        hx = x + w - hw if self.side_left else x
        self.handle.geometry(f"{hw}x{h}+{hx}+{y}")
        self.handle.deiconify()
        SetWindowPos(self.handle_hwnd, HWND_TOPMOST, hx, y, hw, h, SWP_NOACTIVATE | SWP_SHOWWINDOW)
        log.info("handle at %s", (hx, y, hw, h))
        if IsWindowVisible(self.tab_hwnd):
            SetWindowPos(self.tab_hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)

    def on_handle_press(self, e):
        self.resizing = True
        self.resize_start = (e.x_root, self.frame[2])

    def on_handle_motion(self, e):
        if not self.resizing or not self.frame:
            return
        dx = e.x_root - self.resize_start[0]
        w = self.resize_start[1] + (dx if self.side_left else -dx)
        self._apply_width(w)

    def on_handle_release(self, e):
        if not self.resizing:
            return
        self.resizing = False
        self.s["Width"] = int(round(self.frame[2] / self.scale))
        save_settings(self.s)

    def _apply_width(self, wpx):
        x, y, w, h = self.frame
        lo, hi = self.px(MIN_WIDTH), self.px(MAX_WIDTH)
        wpx = int(max(lo, min(hi, wpx)))
        if not self.side_left:
            x = x + w - wpx
        self.frame = (x, y, wpx, h)
        SetWindowPos(self.web, None, x, y, wpx, h, SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS)
        self._place_handle()
        if self.s["EdgeMode"] == "tab":
            self.place_tab(*self.attached_tab_pos(self.frame))

    def set_width(self, dip):
        self.s["Width"] = max(MIN_WIDTH, min(MAX_WIDTH, int(dip)))
        save_settings(self.s)
        if self.shown:
            self._apply_width(self.px(self.s["Width"]))

    # ================= 監視：画面の端・タブ・マウスが離れたら閉じる =================
    def tick(self):
        if self.closing:
            return
        while self.events:
            fn = self.events.popleft()
            try:
                fn()
            except Exception:
                log.exception("event")
            if self.closing:
                return
        try:
            self._tick()
        except Exception:
            log.exception("tick")
        self.root.after(50, self.tick)

    def _tick(self):
        # Ctrl+Alt+D
        pressed = all(GetAsyncKeyState(k) & 0x8000 for k in (VK_CONTROL, VK_MENU, VK_D))
        if pressed and not self.hotkey_prev:
            self.toggle()
        self.hotkey_prev = pressed
        if self.animating or self.resizing:
            return
        p = cursor()

        if not self.shown:
            mode = self.s["EdgeMode"]
            if mode == "tab":
                if not self.tab_down:
                    x, y = self.edge_tab_pos()
                    r = rect_of(self.tab_hwnd)
                    if not IsWindowVisible(self.tab_hwnd) or r.left != x or r.top != y:
                        self.place_tab(x, y)
                over = inside(p, rect_of(self.tab_hwnd), self.px(2))
                # 乗せて 0.4 秒で開く（設定でオフ可）。ボタンを押したまま（ドラッグ中）でも開く
                wants = over and not self.tab_down and (self.s["HoverOpen"] or mouse_down())
                if wants:
                    if self.hover_since is None:
                        self.hover_since = time.time()
                    elif time.time() - self.hover_since > 0.4:
                        self.hover_since = None
                        self.show(by_edge=True)
                else:
                    self.hover_since = None
            elif mode == "direct":
                self.hide_tab()
                m = monitor_at(p.x, p.y)["rect"]
                at_edge = (m.top + 40 < p.y < m.bottom - 40) and \
                    (p.x <= m.left + 1 if self.side_left else p.x >= m.right - 2)
                if at_edge:
                    if self.edge_since is None:
                        self.edge_since = time.time()
                    elif time.time() - self.edge_since >= float(self.s["EdgeDelay"]):
                        self.edge_since = None
                        self.show(by_edge=True)
                else:
                    self.edge_since = None
            else:
                self.hide_tab()
            return

        # ---- 表示中 ----
        x, y, w, h = self.frame
        in_side = inside(p, RECT(x, y, x + w, y + h), self.px(6))
        in_tab = IsWindowVisible(self.tab_hwnd) and inside(p, rect_of(self.tab_hwnd), self.px(4))
        fg = GetForegroundWindow()
        modal = bool(fg) and fg != self.web and GetAncestor(fg, GA_ROOTOWNER) == self.web   # Web のダイアログ
        if fg == self.web:
            self.fg_seen = True
        if in_side or in_tab:
            self.entered = True
            self.left_since = None
            return
        if self.s["Pinned"] or modal or mouse_down() or self.settings_open():
            self.left_since = None
            return
        if not (self.entered or self.opened_by_edge):
            # ショートカットで開いて一度もマウスを乗せず、他をクリックしたら閉じる
            if self.fg_seen and fg != self.web:
                self.hide()
            return
        if self.left_since is None:
            self.left_since = time.time()
        elif time.time() - self.left_since > 0.5:
            self.hide()

    def settings_open(self):
        return self.settings_win is not None and self.settings_win.winfo_exists()

    # ================= 操作 =================
    def set_pinned(self, on):
        self.s["Pinned"] = bool(on)
        save_settings(self.s)
        self.pin_var.set(bool(on))
        self.left_since = None

    def set_side(self, side):
        if side == self.s["Side"]:
            return
        self.hide(animated=False)
        self.s["Side"] = side
        self.side_left = side != "right"
        save_settings(self.s)
        self.tab_y = None
        self._shape_tab()

    def set_edge_mode(self, mode):
        self.s["EdgeMode"] = mode
        save_settings(self.s)
        if mode != "tab" and not self.shown:
            self.hide_tab()

    def reload(self):
        url = sidebar_url(self.s["Url"])
        threading.Thread(target=lambda: self.window.load_url(url), daemon=True).start()

    def open_settings(self):
        if self.settings_open():
            self.settings_win.deiconify()
            self.settings_win.lift()
            return
        SettingsWindow(self)

    def quit_from_web(self):
        log.info("web window closed")
        self.window = None
        self.quit()

    def quit(self):
        if self.closing:
            return
        self.closing = True
        self.cleanup()
        try:
            self.root.quit()
        except Exception:
            pass

    def cleanup(self):
        self.tray_remove()
        if self.mutex:
            CloseHandle(self.mutex)
            self.mutex = None


# ---------------- 設定画面 ----------------
class SettingsWindow:
    MODES = [("tab", "タブを常に表示"), ("direct", "端に置いたらすぐ開く"), ("off", "使わない（Ctrl+Alt+D だけ）")]

    def __init__(self, bar):
        self.bar = bar
        s = bar.s
        self.win = w = tk.Toplevel(bar.root)
        bar.settings_win = w
        w.title(f"{APP_NAME} の設定")
        w.attributes("-topmost", True)
        w.resizable(False, False)
        try:
            w.iconbitmap(ensure_icon())
        except Exception:
            pass
        w.protocol("WM_DELETE_WINDOW", self.close)

        f = ttk.Frame(w, padding=14)
        f.pack(fill="both", expand=True)
        f.columnconfigure(1, weight=1)
        self.row = 0

        def section(text):
            ttk.Label(f, text=text, font=("Segoe UI", 9, "bold")).grid(
                row=self.row, column=0, columnspan=2, sticky="w", pady=(10 if self.row else 0, 4))
            self.row += 1

        def line(label, widget):
            ttk.Label(f, text=label).grid(row=self.row, column=0, sticky="w", padx=(8, 12), pady=3)
            widget.grid(row=self.row, column=1, sticky="we", pady=3)
            self.row += 1

        def check(label, var, cmd):
            ttk.Checkbutton(f, text=label, variable=var, command=cmd).grid(
                row=self.row, column=0, columnspan=2, sticky="w", padx=8, pady=2)
            self.row += 1

        section("ダッシュボード")
        urlf = ttk.Frame(f)
        self.url_var = tk.StringVar(value=s["Url"])
        ent = ttk.Entry(urlf, textvariable=self.url_var, width=40)
        ent.pack(side="left", fill="x", expand=True)
        ent.bind("<Return>", lambda e: self.apply_url())
        ttk.Button(urlf, text="開く", command=self.apply_url).pack(side="left", padx=(6, 0))
        line("URL", urlf)
        ttk.Label(f, text="「?sidebar=1」は自動で付きます", foreground="#888").grid(
            row=self.row, column=1, sticky="w")
        self.row += 1

        section("サイドバー")
        side = ttk.Frame(f)
        self.side_var = tk.StringVar(value=s["Side"])
        for text, val in (("左端", "left"), ("右端", "right")):
            ttk.Radiobutton(side, text=text, value=val, variable=self.side_var,
                            command=lambda: bar.set_side(self.side_var.get())).pack(side="left", padx=(0, 12))
        line("表示位置", side)
        self.width_var = tk.IntVar(value=s["Width"])
        sp = ttk.Spinbox(f, from_=MIN_WIDTH, to=MAX_WIDTH, increment=10, width=8,
                         textvariable=self.width_var, command=self.apply_width)
        sp.bind("<Return>", lambda e: self.apply_width())
        sp.bind("<FocusOut>", lambda e: self.apply_width())
        line("幅（px）", sp)
        self.pin_var = tk.BooleanVar(value=bool(s["Pinned"]))
        check("マウスが離れても閉じない（固定表示）", self.pin_var, lambda: bar.set_pinned(self.pin_var.get()))

        section("画面の端からの開き方")
        labels = [t for _, t in self.MODES]
        cur = next((t for m, t in self.MODES if m == s["EdgeMode"]), labels[0])
        self.mode_var = tk.StringVar(value=cur)
        cb = ttk.Combobox(f, textvariable=self.mode_var, values=labels, state="readonly", width=28)
        cb.bind("<<ComboboxSelected>>", lambda e: bar.set_edge_mode(self.MODES[labels.index(self.mode_var.get())][0]))
        line("開き方", cb)
        self.hover_var = tk.BooleanVar(value=bool(s["HoverOpen"]))
        check("タブにマウスを乗せたら開く", self.hover_var, lambda: self.set_flag("HoverOpen", self.hover_var.get()))
        self.op_var = tk.DoubleVar(value=s["TabOpacity"])
        line("タブの濃さ", ttk.Scale(f, from_=0.2, to=1.0, variable=self.op_var,
                                   command=lambda v: bar.apply_tab_opacity(v)))

        section("一般")
        self.auto_var = tk.BooleanVar(value=get_autostart())
        check("Windows の起動時に自動で起動する", self.auto_var, self.set_autostart)
        ttk.Label(f, text=f"バージョン {VERSION}　表示／非表示：Ctrl+Alt+D", foreground="#888").grid(
            row=self.row, column=0, columnspan=2, sticky="w", padx=8, pady=(4, 0))
        self.row += 1

        btns = ttk.Frame(f)
        ttk.Button(btns, text="閉じる", command=self.close).pack(side="right")
        btns.grid(row=self.row, column=0, columnspan=2, sticky="e", pady=(14, 0))

        w.update_idletasks()
        p = cursor()
        wk = monitor_at(p.x, p.y)["work"]
        x = wk.left + ((wk.right - wk.left) - w.winfo_width()) // 2
        y = wk.top + ((wk.bottom - wk.top) - w.winfo_height()) // 2
        w.geometry(f"+{x}+{y}")
        w.focus_force()

    def set_flag(self, key, value):
        self.bar.s[key] = bool(value)
        save_settings(self.bar.s)

    def apply_url(self):
        v = self.url_var.get().strip() or DEFAULTS["Url"]
        self.url_var.set(v)
        if v != self.bar.s["Url"]:
            self.bar.s["Url"] = v
            save_settings(self.bar.s)
        self.bar.reload()

    def apply_width(self):
        try:
            self.bar.set_width(int(self.width_var.get()))
        except (ValueError, tk.TclError):
            pass
        self.width_var.set(self.bar.s["Width"])

    def set_autostart(self):
        try:
            set_autostart(self.auto_var.get())
        except Exception as e:
            log.exception("autostart")
            messagebox.showerror(APP_NAME, f"自動起動の設定に失敗しました。\n{e}", parent=self.win)
            self.auto_var.set(get_autostart())

    def close(self):
        save_settings(self.bar.s)
        self.bar.settings_win = None
        self.win.destroy()


# ---------------- 起動 ----------------
def main():
    mutex = CreateMutexW(None, False, "Local\\DashboardBarWeb_SingleInstance")
    if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
        log.info("already running")
        h = FindWindowW(None, TAB_TITLE)
        if h:
            PostMessageW(h, WM_APP_ACTIVATE, 0, 0)
        return
    try:
        import webview  # noqa: F401
    except ImportError:
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror(APP_NAME, "pywebview が入っていません。\nPowerShell で次を実行してください。\n\n"
                                       "py -m pip install pywebview")
        return
    try:
        DashboardBar(mutex).run()
    except Exception:
        log.exception("fatal")
        raise


if __name__ == "__main__":
    main()
