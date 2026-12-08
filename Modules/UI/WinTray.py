"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import math
import zlib
import ctypes
import struct
import threading

winreg = None
wintypes = None
win32api = None
win32con = None
win32gui = None
NOTIFYICONDATAW = None
MENUITEMINFOW = None
SHSTOCKICONINFO = None
BITMAPINFOHEADER = None
BITMAPINFO = None
win_errors = (OSError,)

if os.name == "nt":
    import winreg
    import ctypes.wintypes as wintypes
    import win32api # type: ignore
    import win32con # type: ignore
    import win32gui # type: ignore
    win_errors = (OSError, win32gui.error)

def warnMessage(message: str): pass
def errorMessage(message: str): pass

WM_TRAYICON = 0x800A
WM_APP_UPDATE = 0x8001
WM_APP_NOTIFY = 0x8002
NIM_ADD = 0x0
NIM_MODIFY = 0x1
NIM_DELETE = 0x2
NIF_MESSAGE = 0x1
NIF_ICON = 0x2
NIF_TIP = 0x4
NIF_INFO = 0x10
NIIF_INFO = 0x1
NIIF_RESPECT_QUIET_TIME = 0x80

if wintypes is not None:
    class _GUID(ctypes.Structure):
        _fields_ = [("Data1", ctypes.c_uint32), ("Data2", ctypes.c_uint16), ("Data3", ctypes.c_uint16), ("Data4", ctypes.c_ubyte * 8)]
    class _TIMEOUT_VERSION_UNION(ctypes.Union):
        _fields_ = [("uTimeout", wintypes.UINT), ("uVersion", wintypes.UINT)]
    class NOTIFYICONDATAW(ctypes.Structure):
        _anonymous_ = ("_tv",)
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("hWnd", wintypes.HWND),
            ("uID", wintypes.UINT),
            ("uFlags", wintypes.UINT),
            ("uCallbackMessage", wintypes.UINT),
            ("hIcon", wintypes.HICON),
            ("szTip", ctypes.c_wchar * 128),
            ("dwState", wintypes.DWORD),
            ("dwStateMask", wintypes.DWORD),
            ("szInfo", ctypes.c_wchar * 256),
            ("_tv", _TIMEOUT_VERSION_UNION),
            ("szInfoTitle", ctypes.c_wchar * 64),
            ("dwInfoFlags", wintypes.DWORD),
            ("guidItem", _GUID),
            ("hBalloonIcon", wintypes.HICON),
        ]
    class MENUITEMINFOW(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.UINT),
            ("fMask", wintypes.UINT),
            ("fType", wintypes.UINT),
            ("fState", wintypes.UINT),
            ("wID", wintypes.UINT),
            ("hSubMenu", wintypes.HMENU),
            ("hbmpChecked", wintypes.HBITMAP),
            ("hbmpUnchecked", wintypes.HBITMAP),
            ("dwItemData", ctypes.c_size_t),
            ("dwTypeData", ctypes.c_wchar_p),
            ("cch", wintypes.UINT),
            ("hbmpItem", wintypes.HBITMAP),
        ]
    class SHSTOCKICONINFO(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("hIcon", wintypes.HICON),
            ("iSysImageIndex", ctypes.c_int),
            ("iIcon", ctypes.c_int),
            ("szPath", ctypes.c_wchar * 260),
        ]
    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", wintypes.DWORD),
            ("biWidth", wintypes.LONG),
            ("biHeight", wintypes.LONG),
            ("biPlanes", wintypes.WORD),
            ("biBitCount", wintypes.WORD),
            ("biCompression", wintypes.DWORD),
            ("biSizeImage", wintypes.DWORD),
            ("biXPelsPerMeter", wintypes.LONG),
            ("biYPelsPerMeter", wintypes.LONG),
            ("biClrUsed", wintypes.DWORD),
            ("biClrImportant", wintypes.DWORD),
        ]
    class BITMAPINFO(ctypes.Structure):
        _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wintypes.DWORD * 3)]

# Menu Items
class TraySep: pass
def call_tray_cb(cb, *args):
    if not callable(cb): return cb
    fn = getattr(cb, "__func__", cb)
    code = getattr(fn, "__code__", None)
    if code is not None:
        if code.co_flags & 0x04: return cb(*args)
        bound_self = 1 if getattr(cb, "__self__", None) is not None else 0
        pos_args = max(0, code.co_argcount - bound_self)
        return cb(*args[:pos_args])
    try: return cb(*args)
    except TypeError: return cb()
class Menu:
    SEPARATOR = TraySep()
    def __init__(self, *items): self.items = tuple(items)
class MenuItem:
    def __init__(self, text, action=None, checked=None, radio=False, default=False, visible=True, enabled=True):
        self.text = text
        self.action = action
        self.checked = checked
        self.radio = bool(radio)
        self.default = bool(default)
        self.visible = visible
        self.enabled = enabled
    def is_submenu(self) -> bool: return isinstance(self.action, Menu)
    def is_visible(self, icon=None) -> bool: return bool(call_tray_cb(self.visible, icon) if callable(self.visible) else self.visible)
    def is_enabled(self, icon=None) -> bool: return bool(call_tray_cb(self.enabled, icon) if callable(self.enabled) else self.enabled)
    def is_checked(self, icon=None) -> bool:
        if self.checked is None: return False
        return bool(call_tray_cb(self.checked, icon) if callable(self.checked) else self.checked)
    def get_text(self, icon=None) -> str:
        val = call_tray_cb(self.text, icon) if callable(self.text) else self.text
        return "" if val is None else str(val)
def build_menu_spec(menu: Menu, icon=None) -> list[dict]:
    if not isinstance(menu, Menu): return []
    raw = []
    for entry in menu.items:
        if entry is Menu.SEPARATOR:
            if raw and not raw[-1]["sep"]: raw.append({"sep": True})
            continue
        if not isinstance(entry, MenuItem) or not entry.is_visible(icon): continue
        if entry.is_submenu():
            sub_spec = build_menu_spec(entry.action, icon)
            if not sub_spec: continue
            raw.append({"sep": False, "text": entry.get_text(icon), "enabled": entry.is_enabled(icon), "checked": entry.is_checked(icon), "radio": bool(entry.radio and entry.checked is not None), "default": entry.default, "item": entry, "children": sub_spec})
        else:
            raw.append({"sep": False, "text": entry.get_text(icon), "enabled": entry.is_enabled(icon), "checked": entry.is_checked(icon), "radio": bool(entry.radio and entry.checked is not None), "default": entry.default, "item": entry, "children": None})
    while raw and raw[-1]["sep"]: raw.pop()
    return raw

# Theme & Icon Helpers
cached_stock_icons = {}
cached_button_rects = {}
def is_dark_mode() -> bool:
    if os.name != "nt" or winreg is None: return False
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
            val, _ = winreg.QueryValueEx(k, "AppsUseLightTheme")
            return int(val) == 0
    except (OSError, ValueError): return False
def get_win11_palette(dark: bool=None) -> dict:
    if dark is None: dark = is_dark_mode()
    font = ("Segoe UI", 9) if os.name == "nt" else None
    if dark:
        return {
            "dark": True, "bg": "#202020", "card": "#2B2B2B",
            "btn_bg": "#333333", "btn_hover": "#3D3D3D",
            "accent": "#0067C0", "accent_hover": "#1975C5",
            "fg": "#F3F3F3", "muted": "#A6A6A6", "border": "#3D3D3D",
            "sel_bg": "#005FB8", "sel_fg": "#FFFFFF", "font": font
        }
    return {
        "dark": False, "bg": "#F3F3F3", "card": "#FFFFFF",
        "btn_bg": "#FBFBFB", "btn_hover": "#EAEAEA",
        "accent": "#0067C0", "accent_hover": "#1975C5",
        "fg": "#1A1A1A", "muted": "#5C5C5C", "border": "#D9D9D9",
        "sel_bg": "#0067C0", "sel_fg": "#FFFFFF", "font": font
    }
def enable_dpi_awareness():
    if os.name != "nt" or wintypes is None: return
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.SetProcessDpiAwarenessContext.argtypes = [ctypes.c_void_p]
        user32.SetProcessDpiAwarenessContext.restype = wintypes.BOOL
        if user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)): return
    except (OSError, AttributeError): pass
    try:
        shcore = ctypes.WinDLL("shcore", use_last_error=True)
        shcore.SetProcessDpiAwareness.argtypes = [ctypes.c_int]
        shcore.SetProcessDpiAwareness.restype = ctypes.c_long
        shcore.SetProcessDpiAwareness(1)
    except (OSError, AttributeError): pass
def apply_win11_window_theme(win) -> dict:
    dark = is_dark_mode()
    colors = get_win11_palette(dark)
    try: win.configure(bg=colors["bg"])
    except (AttributeError, RuntimeError): pass
    if os.name != "nt" or wintypes is None: return colors
    try:
        win.update_idletasks()
        user32 = ctypes.windll.user32
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND
        wid = int(win.winfo_id())
        hwnd = user32.GetParent(wid) or wid
        dwm = ctypes.WinDLL("dwmapi", use_last_error=True)
        dwm.DwmSetWindowAttribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
        dwm.DwmSetWindowAttribute.restype = ctypes.c_long
        dark_val = ctypes.c_int(1 if dark else 0)
        if dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark_val), ctypes.sizeof(dark_val)) != 0:
            dwm.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(dark_val), ctypes.sizeof(dark_val))
        corner_val = ctypes.c_int(2)
        dwm.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(corner_val), ctypes.sizeof(corner_val))
        cap_val = ctypes.c_uint32(0x00202020 if dark else 0x00F3F3F3)
        dwm.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(cap_val), ctypes.sizeof(cap_val))
    except (OSError, AttributeError, ValueError, RuntimeError): pass
    return colors
def is_win11() -> bool:
    if os.name != "nt": return False
    try: return int(sys.getwindowsversion().build) >= 22000
    except AttributeError: return False
def encode_rgba_png(w: int, h: int, rgba: bytes) -> bytes:
    def _chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    stride = w * 4
    raw = bytearray((stride + 1) * h)
    for y in range(h):
        raw[y * (stride + 1)] = 0
        raw[y * (stride + 1) + 1:(y + 1) * (stride + 1)] = rgba[y * stride:(y + 1) * stride]
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(bytes(raw), 6)) + _chunk(b"IEND", b"")
def get_rounded_rect_png(w: int, h: int, radius: int, hex_color: str, border_color: str=None) -> bytes:
    w, h = max(1, int(w)), max(1, int(h))
    rad = max(0, min(int(radius), w // 2, h // 2))
    hx = str(hex_color or "#0067C0").lstrip("#")
    if len(hx) != 6: hx = "0067C0"
    bhx = str(border_color).lstrip("#") if border_color else ""
    if bhx and len(bhx) != 6: bhx = ""
    key = (w, h, rad, hx.lower(), bhx.lower())
    if key in cached_button_rects: return cached_button_rects[key]
    r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    f_px = bytes((r, g, b, 255))
    rgba = bytearray(w * h * 4)
    if not bhx:
        if rad <= 0: rgba[:] = f_px * (w * h)
        else:
            mid_row = f_px * (w - 2 * rad)
            full_row = f_px * w
            for y in range(rad, h - rad):
                off = y * w * 4
                rgba[off:off + w * 4] = full_row
            for y in range(rad):
                row_top = y * w * 4 + rad * 4
                row_bot = (h - 1 - y) * w * 4 + rad * 4
                rgba[row_top:row_top + len(mid_row)] = mid_row
                rgba[row_bot:row_bot + len(mid_row)] = mid_row
                dy = (rad - 0.5) - y
                for x in range(rad):
                    dx = (rad - 0.5) - x
                    cov = max(0.0, min(1.0, rad - math.hypot(dx, dy)))
                    if cov <= 0.0: continue
                    px = bytes((r, g, b, int(round(255.0 * cov))))
                    for ry in (y, h - 1 - y):
                        for rx in (x, w - 1 - x):
                            p = (ry * w + rx) * 4
                            rgba[p:p + 4] = px
    else:
        br, bg, bb = int(bhx[0:2], 16), int(bhx[2:4], 16), int(bhx[4:6], 16)
        b_px = bytes((br, bg, bb, 255))
        if rad <= 0:
            edge_row = b_px * w
            mid_row = b_px + (f_px * max(0, w - 2)) + b_px if w >= 2 else edge_row
            for y in range(h):
                off = y * w * 4
                rgba[off:off + w * 4] = edge_row if (y == 0 or y == h - 1) else mid_row
        else:
            irad = max(0, rad - 1)
            mid_full = b_px + (f_px * max(0, w - 2)) + b_px
            for y in range(rad, h - rad):
                off = y * w * 4
                rgba[off:off + w * 4] = mid_full
            for y in range(rad):
                mid_span = (b_px if y == 0 else f_px) * (w - 2 * rad)
                row_top = y * w * 4 + rad * 4
                row_bot = (h - 1 - y) * w * 4 + rad * 4
                rgba[row_top:row_top + len(mid_span)] = mid_span
                rgba[row_bot:row_bot + len(mid_span)] = mid_span
                dy = (rad - 0.5) - y
                for x in range(rad):
                    dx = (rad - 0.5) - x
                    outer_cov = max(0.0, min(1.0, rad - math.hypot(dx, dy)))
                    if outer_cov <= 0.0: continue
                    if x < 1 or y < 1: inner_cov = 0.0
                    elif irad <= 0: inner_cov = 1.0
                    elif x < 1 + irad and y < 1 + irad:
                        idx = (1 + irad - 0.5) - x
                        idy = (1 + irad - 0.5) - y
                        inner_cov = max(0.0, min(1.0, irad - math.hypot(idx, idy)))
                    else: inner_cov = 1.0
                    cr = int(round(br * (1.0 - inner_cov) + r * inner_cov))
                    cg = int(round(bg * (1.0 - inner_cov) + g * inner_cov))
                    cb = int(round(bb * (1.0 - inner_cov) + b * inner_cov))
                    px = bytes((cr, cg, cb, int(round(255.0 * outer_cov))))
                    for ry in (y, h - 1 - y):
                        for rx in (x, w - 1 - x):
                            p = (ry * w + rx) * 4
                            rgba[p:p + 4] = px
    png = encode_rgba_png(w, h, bytes(rgba))
    cached_button_rects[key] = png
    return png
def get_stock_icon_png(kind: str="info") -> bytes:
    key = str(kind or "info").lower()
    if key in cached_stock_icons: return cached_stock_icons[key]
    if os.name != "nt" or wintypes is None or SHSTOCKICONINFO is None or BITMAPINFO is None: return b""
    siid = {"info": 79, "warning": 78, "error": 80, "question": 23}.get(key, 79)
    idi = {"info": 32516, "warning": 32515, "error": 32513, "question": 32514}.get(key, 32516)
    hicon = 0
    try:
        sh32 = ctypes.windll.shell32
        user32 = ctypes.windll.user32
        gdi = ctypes.windll.gdi32
        sh32.SHGetStockIconInfo.argtypes = [wintypes.UINT, wintypes.UINT, ctypes.POINTER(SHSTOCKICONINFO)]
        sh32.SHGetStockIconInfo.restype = ctypes.c_long
        user32.LoadImageW.argtypes = [wintypes.HINSTANCE, ctypes.c_void_p, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
        user32.LoadImageW.restype = wintypes.HANDLE
        user32.DestroyIcon.argtypes = [wintypes.HICON]
        user32.DestroyIcon.restype = wintypes.BOOL
        user32.DrawIconEx.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.HICON, ctypes.c_int, ctypes.c_int, wintypes.UINT, wintypes.HBRUSH, wintypes.UINT]
        user32.DrawIconEx.restype = wintypes.BOOL
        gdi.CreateCompatibleDC.argtypes = [wintypes.HDC]
        gdi.CreateCompatibleDC.restype = wintypes.HDC
        gdi.DeleteDC.argtypes = [wintypes.HDC]
        gdi.DeleteDC.restype = wintypes.BOOL
        gdi.CreateDIBSection.argtypes = [wintypes.HDC, ctypes.POINTER(BITMAPINFO), wintypes.UINT, ctypes.POINTER(ctypes.c_void_p), wintypes.HANDLE, wintypes.DWORD]
        gdi.CreateDIBSection.restype = wintypes.HBITMAP
        gdi.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
        gdi.SelectObject.restype = wintypes.HGDIOBJ
        gdi.DeleteObject.argtypes = [wintypes.HGDIOBJ]
        gdi.DeleteObject.restype = wintypes.BOOL
        sz = max(32, int(win32api.GetSystemMetrics(win32con.SM_CXICON))) if win32api and win32con else 32
        sii = SHSTOCKICONINFO()
        sii.cbSize = ctypes.sizeof(SHSTOCKICONINFO)
        if sh32.SHGetStockIconInfo(siid, 0x00000100, ctypes.byref(sii)) == 0 and sii.hIcon:
            hicon = int(sii.hIcon)
        else:
            hicon = int(user32.LoadImageW(None, ctypes.c_void_p(idi), 1, sz, sz, 0x00008000) or 0)
        if not hicon: return b""
        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = sz
        bmi.bmiHeader.biHeight = -sz
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bmi.bmiHeader.biCompression = 0
        bits = ctypes.c_void_p()
        hdc = gdi.CreateCompatibleDC(0)
        if not hdc: return b""
        hbmp = gdi.CreateDIBSection(hdc, ctypes.byref(bmi), 0, ctypes.byref(bits), 0, 0)
        if not hbmp or not bits.value:
            gdi.DeleteDC(hdc)
            return b""
        old_obj = gdi.SelectObject(hdc, hbmp)
        try:
            ctypes.memset(bits.value, 0, sz * sz * 4)
            user32.DrawIconEx(hdc, 0, 0, hicon, sz, sz, 0, 0, 0x0003)
            bgra = ctypes.string_at(bits.value, sz * sz * 4)
        finally:
            if old_obj: gdi.SelectObject(hdc, old_obj)
            gdi.DeleteObject(hbmp)
            gdi.DeleteDC(hdc)
        n = sz * sz * 4
        has_alpha = any(bgra[i + 3] != 0 for i in range(0, n, 4))
        rgba = bytearray(n)
        for i in range(0, n, 4):
            b, g, r, a = bgra[i], bgra[i + 1], bgra[i + 2], bgra[i + 3]
            if not has_alpha:
                rgba[i], rgba[i + 1], rgba[i + 2] = r, g, b
                rgba[i + 3] = 255 if (r or g or b) else 0
            elif a == 0:
                rgba[i] = rgba[i + 1] = rgba[i + 2] = rgba[i + 3] = 0
            elif a == 255:
                rgba[i], rgba[i + 1], rgba[i + 2], rgba[i + 3] = r, g, b, 255
            else:
                rgba[i] = min(255, (r * 255) // a)
                rgba[i + 1] = min(255, (g * 255) // a)
                rgba[i + 2] = min(255, (b * 255) // a)
                rgba[i + 3] = a
        png = encode_rgba_png(sz, sz, bytes(rgba))
        cached_stock_icons[key] = png
        return png
    except (OSError, AttributeError, ValueError) as err:
        warnMessage(f"Failed reading Windows stock icon ({key}): {err}")
        return b""
    finally:
        if hicon:
            try: ctypes.windll.user32.DestroyIcon(hicon)
            except (OSError, AttributeError): pass
def apply_tray_dark_mode(hwnd=None):
    if os.name != "nt": return
    try: ux = ctypes.WinDLL("uxtheme", use_last_error=True)
    except OSError: return
    try:
        set_mode = ux[135]
        set_mode.argtypes = [ctypes.c_int]
        set_mode.restype = ctypes.c_int
        set_mode(1)
    except (OSError, IndexError, ValueError): pass
    if hwnd and wintypes is not None:
        try:
            allow_win = ux[133]
            allow_win.argtypes = [wintypes.HWND, wintypes.BOOL]
            allow_win.restype = wintypes.BOOL
            allow_win(hwnd, True)
        except (OSError, IndexError, ValueError): pass
    try:
        flush_fn = ux[136]
        flush_fn.argtypes = []
        flush_fn.restype = None
        flush_fn()
    except (OSError, IndexError, ValueError): pass
def append_win_menu_item(hmenu: int, pos: int, menu_info):
    user32 = ctypes.windll.user32
    user32.InsertMenuItemW.argtypes = [wintypes.HMENU, wintypes.UINT, wintypes.BOOL, ctypes.POINTER(MENUITEMINFOW)]
    user32.InsertMenuItemW.restype = wintypes.BOOL
    user32.InsertMenuItemW(hmenu, pos, True, ctypes.byref(menu_info))
def create_win_popup_menu(spec: list[dict], id_map: dict, next_id: list[int]) -> int:
    hmenu = win32gui.CreatePopupMenu()
    for pos, node in enumerate(spec):
        menu_info = MENUITEMINFOW()
        menu_info.cbSize = ctypes.sizeof(MENUITEMINFOW)
        if node["sep"]:
            menu_info.fMask = 0x100
            menu_info.fType = 0x800
            append_win_menu_item(hmenu, pos, menu_info)
            continue
        cmd_id = next_id[0]
        next_id[0] += 1
        safe_txt = str(node["text"] or "").replace("&", "&&")
        state_flags = 0x0 if node["enabled"] else 0x3
        if node["checked"]: state_flags |= 0x8
        if node["default"]: state_flags |= 0x1000
        type_flags = 0x200 if (node["radio"] and node["checked"]) else 0x0
        if node["children"] is not None:
            menu_info.hSubMenu = create_win_popup_menu(node["children"], id_map, next_id)
            menu_info.fMask = 0x147
        else:
            id_map[cmd_id] = node["item"]
            menu_info.fMask = 0x143
        menu_info.wID = cmd_id
        menu_info.fType = type_flags
        menu_info.fState = state_flags
        menu_info.dwTypeData = safe_txt
        menu_info.cch = len(safe_txt)
        append_win_menu_item(hmenu, pos, menu_info)
    return hmenu

# Tray Icon
class Icon:
    def __init__(self, name: str, icon: str=None, title: str="", menu: Menu=None):
        self.name = str(name or "NordWireConnect")
        self._icon_path = icon if isinstance(icon, str) else ""
        self._title = str(title or self.name)[:127]
        self._menu = menu if isinstance(menu, Menu) else Menu()
        self._visible = False
        self._hwnd = None
        self._added = False
        self._stopping = False
        self._lock = threading.Lock()
        self._thread = None
        self._hicon_cache = {}
        self._fallback_hicon = None
        self._pending_notify = None
        self._taskbar_msg = None
        self._menu_open = False
    @property
    def visible(self) -> bool: return self._visible
    @visible.setter
    def visible(self, value: bool):
        with self._lock:
            self._visible = bool(value)
            tray_hwnd = self._hwnd
        if tray_hwnd and os.name == "nt" and win32gui:
            try: win32gui.PostMessage(tray_hwnd, WM_APP_UPDATE, 0, 0)
            except win_errors: pass
    @property
    def icon(self) -> str: return self._icon_path
    @icon.setter
    def icon(self, value: str):
        new_path = value if isinstance(value, str) else ""
        with self._lock:
            if new_path == self._icon_path: return
            self._icon_path = new_path
            tray_hwnd = self._hwnd
        if tray_hwnd and os.name == "nt" and win32gui:
            try: win32gui.PostMessage(tray_hwnd, WM_APP_UPDATE, 0, 0)
            except win_errors: pass
    @property
    def title(self) -> str: return self._title
    @title.setter
    def title(self, value: str):
        new_title = str(value or "")[:127]
        with self._lock:
            if new_title == self._title: return
            self._title = new_title
            tray_hwnd = self._hwnd
        if tray_hwnd and os.name == "nt" and win32gui:
            try: win32gui.PostMessage(tray_hwnd, WM_APP_UPDATE, 0, 0)
            except win_errors: pass
    @property
    def menu(self) -> Menu: return self._menu
    @menu.setter
    def menu(self, value: Menu):
        with self._lock: self._menu = value if isinstance(value, Menu) else Menu()
    def update_menu(self): pass
    def notify(self, message: str, title: str=""):
        info_title = str(title or self.name)[:63]
        info_msg = str(message or "")[:255]
        with self._lock:
            self._pending_notify = (info_title, info_msg)
            tray_hwnd = self._hwnd
        if tray_hwnd and os.name == "nt" and win32gui:
            try: win32gui.PostMessage(tray_hwnd, WM_APP_NOTIFY, 0, 0)
            except win_errors: pass
    def stop(self):
        with self._lock:
            self._stopping = True
            self._visible = False
            tray_hwnd = self._hwnd
        if tray_hwnd and os.name == "nt" and win32gui:
            try: win32gui.PostMessage(tray_hwnd, win32con.WM_CLOSE, 0, 0)
            except win_errors: pass
    def run_detached(self, setup=None):
        self._stopping = False
        if os.name != "nt":
            if callable(setup): threading.Thread(target=setup, args=(self,), daemon=True).start()
            return
        self._thread = threading.Thread(target=self._run_loop, args=(setup,), daemon=True)
        self._thread.start()
    def _get_hicon(self, path: str) -> int:
        if path and path in self._hicon_cache: return self._hicon_cache[path]
        if path and os.path.isfile(path):
            try:
                cx = win32api.GetSystemMetrics(win32con.SM_CXSMICON)
                cy = win32api.GetSystemMetrics(win32con.SM_CYSMICON)
                hicon = win32gui.LoadImage(0, path, win32con.IMAGE_ICON, cx, cy, win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE)
                if hicon:
                    self._hicon_cache[path] = hicon
                    return hicon
            except win_errors as err: warnMessage(f"Could not load tray icon ({path}): {err}")
        if not self._fallback_hicon: self._fallback_hicon = win32gui.LoadIcon(0, win32con.IDI_APPLICATION)
        return self._fallback_hicon
    def _shell_nid(self, msg_code: int, flags: int, hicon: int=0, tip: str="", info_title: str="", info_msg: str=""):
        if not self._hwnd or NOTIFYICONDATAW is None: return False
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self._hwnd
        nid.uID = 1
        nid.uFlags = flags
        nid.uCallbackMessage = WM_TRAYICON
        nid.hIcon = hicon or 0
        nid.szTip = tip[:127]
        if flags & NIF_INFO:
            nid.szInfoTitle = info_title[:63]
            nid.szInfo = info_msg[:255]
            nid.dwInfoFlags = NIIF_INFO | NIIF_RESPECT_QUIET_TIME
        return bool(ctypes.windll.shell32.Shell_NotifyIconW(msg_code, ctypes.byref(nid)))
    def _sync_icon(self):
        if not self._hwnd: return
        with self._lock:
            visible, icon_path, tip, added = self._visible, self._icon_path, self._title, self._added
        if not visible:
            if added:
                self._shell_nid(NIM_DELETE, 0)
                with self._lock: self._added = False
            return
        hicon = self._get_hicon(icon_path)
        flags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        if not added:
            if self._shell_nid(NIM_ADD, flags, hicon=hicon, tip=tip):
                with self._lock: self._added = True
        else: self._shell_nid(NIM_MODIFY, flags, hicon=hicon, tip=tip)
    def _show_notification(self):
        with self._lock:
            pair = self._pending_notify
            self._pending_notify = None
            visible, added, tip, icon_path = self._visible, self._added, self._title, self._icon_path
        if not pair or not self._hwnd: return
        if visible and not added: self._sync_icon()
        if not self._added:
            hicon = self._get_hicon(icon_path)
            if self._shell_nid(NIM_ADD, NIF_MESSAGE | NIF_ICON | NIF_TIP, hicon=hicon, tip=tip):
                with self._lock: self._added = True; self._visible = True
        self._shell_nid(NIM_MODIFY, NIF_INFO, info_title=pair[0], info_msg=pair[1])
    def _popup_menu(self):
        if self._menu_open or not self._hwnd: return
        self._menu_open = True
        try:
            with self._lock: cur_menu = self._menu
            spec = build_menu_spec(cur_menu, self)
            if not spec: return
            id_map = {}
            next_id = [1000]
            hmenu = create_win_popup_menu(spec, id_map, next_id)
            try:
                pos = win32gui.GetCursorPos()
                win32gui.SetForegroundWindow(self._hwnd)
                cmd = win32gui.TrackPopupMenu(hmenu, 0x0000 | 0x0020 | 0x0100 | 0x0080 | 0x0002, pos[0], pos[1], 0, self._hwnd, None)
                win32gui.PostMessage(self._hwnd, win32con.WM_NULL, 0, 0)
            finally: win32gui.DestroyMenu(hmenu)
            if cmd and cmd in id_map:
                picked = id_map[cmd]
                if callable(picked.action):
                    try: call_tray_cb(picked.action, self, picked)
                    except Exception as err: errorMessage(f"Tray menu item ({picked.get_text(self)}) failed: {err}")
        except win_errors as err: warnMessage(f"Tray menu popup failed: {err}")
        finally: self._menu_open = False
    def _cleanup_resources(self):
        if self._added:
            try: self._shell_nid(NIM_DELETE, 0)
            except win_errors: pass
            self._added = False
        for hicon in list(self._hicon_cache.values()):
            try: win32gui.DestroyIcon(hicon)
            except win_errors: pass
        self._hicon_cache.clear()
    def _wnd_proc(self, hwnd, msg, wparam, lparam):
        if self._taskbar_msg and msg == self._taskbar_msg:
            with self._lock: self._added = False
            self._sync_icon()
            return 0
        if msg == WM_APP_UPDATE:
            self._sync_icon()
            return 0
        if msg == WM_APP_NOTIFY:
            self._show_notification()
            return 0
        if msg == WM_TRAYICON:
            if lparam in (win32con.WM_RBUTTONUP, win32con.WM_LBUTTONUP): self._popup_menu()
            return 0
        if msg == win32con.WM_SETTINGCHANGE:
            apply_tray_dark_mode(hwnd)
            return 0
        if msg == win32con.WM_CLOSE:
            self._cleanup_resources()
            win32gui.DestroyWindow(hwnd)
            return 0
        if msg == win32con.WM_DESTROY:
            self._cleanup_resources()
            self._hwnd = None
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)
    def _run_loop(self, setup):
        hinst = win32api.GetModuleHandle(None)
        cls_name = f"NordWireConnectTray_{id(self)}"
        apply_tray_dark_mode()
        self._taskbar_msg = win32gui.RegisterWindowMessage("TaskbarCreated")
        wc = win32gui.WNDCLASS()
        wc.hInstance = hinst
        wc.lpszClassName = cls_name
        wc.lpfnWndProc = self._wnd_proc
        try: atom = win32gui.RegisterClass(wc)
        except win_errors: atom = cls_name
        tray_hwnd = win32gui.CreateWindow(atom, cls_name, win32con.WS_OVERLAPPED, 0, 0, 0, 0, 0, 0, hinst, None)
        apply_tray_dark_mode(tray_hwnd)
        with self._lock:
            self._hwnd = tray_hwnd
            already_stopping = self._stopping
        if already_stopping:
            try: win32gui.DestroyWindow(tray_hwnd)
            except win_errors: pass
            return
        if callable(setup): threading.Thread(target=setup, args=(self,), daemon=True).start()
        self._sync_icon()
        win32gui.PumpMessages()
        try: win32gui.UnregisterClass(cls_name, hinst)
        except win_errors: pass
