"""Gives the app's Edge window its own taskbar identity, so it shows and pins with the app's icon."""
import ctypes, os, sys, time, uuid
from ctypes import wintypes

HERE = os.path.dirname(os.path.abspath(__file__))
TITLE = "Daily Work"
APP_ID = "DailyWork.Planner"


class GUID(ctypes.Structure):
    _fields_ = [("bytes", ctypes.c_ubyte * 16)]

    def __init__(self, text):
        super().__init__((ctypes.c_ubyte * 16)(*uuid.UUID(text).bytes_le))


class KEY(ctypes.Structure):
    _fields_ = [("fmtid", GUID), ("pid", wintypes.DWORD)]


class VALUE(ctypes.Structure):
    _fields_ = [("vt", ctypes.c_ushort), ("reserved", ctypes.c_ushort * 3), ("text", ctypes.c_wchar_p), ("spare", ctypes.c_void_p)]


def key(pid):
    return KEY(GUID("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), pid)


def method(store, index, *types):
    table = ctypes.cast(store, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    return ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, *types)(table[index])


def app_windows():
    """Edge app windows showing this app (a browser tab has a longer title)."""
    user32 = ctypes.windll.user32
    found = []

    def look(hwnd, _):
        title, kind = ctypes.create_unicode_buffer(200), ctypes.create_unicode_buffer(200)
        user32.GetWindowTextW(hwnd, title, 200)
        user32.GetClassNameW(hwnd, kind, 200)
        if user32.IsWindowVisible(hwnd) and title.value == TITLE and kind.value.startswith("Chrome_WidgetWin"):
            found.append(hwnd)
        return True

    callback = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)(look)
    user32.EnumWindows(callback, 0)
    return found


def brand(hwnd):
    shell = ctypes.windll.shell32
    shell.SHGetPropertyStoreForWindow.argtypes = [wintypes.HWND, ctypes.POINTER(GUID), ctypes.POINTER(ctypes.c_void_p)]
    store = ctypes.c_void_p()
    if shell.SHGetPropertyStoreForWindow(hwnd, ctypes.byref(GUID("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99")), ctypes.byref(store)):
        return False
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    values = [(2, f'"{pythonw}" "{os.path.join(HERE, "app.py")}"'),  # what a pinned icon runs
              (4, "Daily Work Planner"),
              (3, os.path.join(HERE, "icon.ico") + ",0"),
              (5, APP_ID)]  # the identity goes last
    set_value = method(store, 6, ctypes.POINTER(KEY), ctypes.POINTER(VALUE))
    ok = all(set_value(store, ctypes.byref(key(pid)), ctypes.byref(VALUE(31, text=text))) == 0 for pid, text in values)
    ok = method(store, 7)(store) == 0 and ok
    method(store, 2)(store)
    return ok


def brand_when_open(seconds=20):
    ctypes.windll.ole32.CoInitialize(None)
    end = time.time() + seconds
    done = {}
    while time.time() < end:
        for hwnd in app_windows():
            if done.get(hwnd, 0) < 3:  # repeated, in case Edge sets its own after loading
                brand(hwnd)
                done[hwnd] = done.get(hwnd, 0) + 1
        if done and all(n >= 3 for n in done.values()):
            break
        time.sleep(1)
    return len(done)
