"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import re
import sys
import copy
import json
import time
import array
import socket
import struct
import typing
import logging
import datetime
import platform
import functools
import threading
import traceback
import tkinter as tk
from queue import Queue
from tkinter import font as tkfont
from tkinter import messagebox as tk_messagebox
from Modules.UI import WinTray
from Modules import PyKits, System

# Runtime
pip_class = PyKits.pip()
terminal = PyKits.Terminal()
nord_socket = System.SecureIPCClient()
safe_version_re = re.compile(r"^[0-9]+(?:\.[0-9]+){1,3}[A-Za-z0-9.\-]{0,16}$")
expected_update_signers = ("EfazDev",)
requests = PyKits.request(throw_exceptions=False)
main_os = platform.system()
work_queue = Queue()
class EventQueue(Queue):
    def put(self, item, block: bool=True, timeout=None):
        super().put(item, block=block, timeout=timeout)
        root = tk_root
        if root is not None:
            try: root.event_generate("<<UIQueue>>", when="tail")
            except Exception: pass
ui_queue = EventQueue()
asn_lock = threading.Lock()
cache_lock = threading.Lock()
dns_cache_lock = threading.Lock()
allowlist_domain_lock = threading.Lock()
ovpn_crypto_lock = threading.Lock()
system_class = System.system
plan_timer = 0
stat_count = 0
since_connected = 0
connect_monotonic_time = 0.0
app_logger = None
reconnect_queued = threading.Event()
last_tunnel_rx = 0
last_tunnel_tx = 0
last_swapped_server_id = None
last_tray_signature = None
pause_until_monotonic = 0.0
paused_target = None
active_tunnel_mtu = None
last_physical_ips = frozenset()
excluded_maintenance_hosts = {}
active_pq_state = {
    "active": False,
    "pq_secret": None,
    "wg_secret": None,
    "wg_public": None,
    "server_public": None,
    "server_public_b64": "",
    "pq_shared": None,
    "version": 1,
    "last_rekey": 0.0,
    "last_ok_rekey": 0.0,
    "fail_count": 0,
    "rekeyed_handshake_ts": None,
    "rekey_retry_after": 0.0,
    "rekeyed_in_cycle": False
}
cached_cybersec_ips = {"ips": [], "updated_at": 0.0}
cached_user_insights = {"loaded": False, "latitude": None, "longitude": None, "country_code": "", "updated_at": 0.0}
dns_ip_cache = {"loaded": False, "hosts": {}}
cached_openvpn_crypto = {"loaded": False, "ca_pem": "", "tls_auth_pem": "", "updated_at": 0.0}
resolved_allowlist_domain_ips = {}
nord_server_groups = {
    "all": ("All Servers", None),
    "standard": ("Standard VPN", 11),
    "p2p": ("P2P", 15),
    "double_vpn": ("Double VPN", 1),
    "onion_over_vpn": ("Onion Over VPN", 3),
    "obfuscated": ("Obfuscated Servers", 17),
    "dedicated_ip": ("Dedicated IP", 9)
}
vpn_protocols = (
    ("auto", "Auto (WireGuard -> OpenVPN)"),
    ("wireguard", "WireGuard"),
    ("openvpn", "OpenVPN (Auto: TCP -> UDP)"),
    ("openvpn_tcp", "OpenVPN (TCP Only)"),
    ("openvpn_udp", "OpenVPN (UDP Only)"),
)
valid_vpn_protocols = tuple(k for k, _ in vpn_protocols)
pause_intervals = ((300, "5 Minutes"), (900, "15 Minutes"), (1800, "30 Minutes"), (3600, "1 Hour"), (86400, "24 Hours"))
wireguard_tech_filter = "&filters[servers_technologies][identifier]=wireguard_udp"
openvpn_tcp_tech_filter = "&filters[servers_technologies][identifier]=openvpn_tcp"
openvpn_udp_tech_filter = "&filters[servers_technologies][identifier]=openvpn_udp"
probe_endpoints = (("1.1.1.1", 443), ("8.8.8.8", 443), ("9.9.9.9", 53))
pre_program_files = system_class.program_files
app_data_path = system_class.app_data_path
wireguard_location = os.path.join(pre_program_files, "WireGuard")
program_files = os.path.join(pre_program_files, "NordWireConnect")
one_instance_lock = None
private_key = None
plan_reminded = False
data_reminded = False
debug_mode = False
base_config = {
    "access_token": "",
    "encrypted_private_key": "",
    "username": "",
    "openvpn_username": "",
    "openvpn_password": "",
    "nordvpn_email": "",
    "persistent_keepalive": 25,
    "mtu": None,
    "last_version": None,
    "dns": "103.86.96.100, 103.86.99.100", # NordVPN DNS
    "server": "auto",
    "server_group": "all",
    "protocol": "auto",
    "auto_connect": True,
    "notifications": True,
    "optimize_server_list": False,
    "default_location": "auto",
    "load_swapping": False,
    "load_swapping_threshold": 50,
    "split_lan_routing": False,
    "routing_leak_protection": True,
    "dns_ip_cache_fallback": True,
    "instant_reject_ipv6": True,
    "post_quantum": True,
    "allowlisted_subnets": [],
    "allowlisted_domains": [],
    "loss_connect_protection": True,
    "server_health_monitor": True,
    "threat_protection_lite": False,
    "track_servers": True,
    "server_history": None,
    "asn_server_list": False,
    "plan_renewal_reminder": False,
    "plan_renewal_data": None,
    "plan_reminder_level": 5,
    "monthly_data_usage": None,
    "total_data_usage": None,
    "data_usage_reminder": False,
    "usage_reminder_level": 3,
    "connection_channel": None,
    "check_for_updates": True,
    "data_encrypted": False,
    "beta_updates": False,
    "debug_mode": False
}
config_data = copy.deepcopy(base_config)
config_data_type_allowed = {
    "access_token": str,
    "encrypted_private_key": str,
    "username": str,
    "openvpn_username": str,
    "openvpn_password": str,
    "nordvpn_email": str,
    "persistent_keepalive": int,
    "mtu": typing.Union[int, None],
    "dns": str,
    "last_version": typing.Union[str, None],
    "server": str,
    "server_group": str,
    "protocol": str,
    "auto_connect": bool,
    "notifications": bool,
    "optimize_server_list": bool,
    "default_location": str,
    "load_swapping": bool,
    "load_swapping_threshold": int,
    "split_lan_routing": bool,
    "routing_leak_protection": bool,
    "dns_ip_cache_fallback": bool,
    "instant_reject_ipv6": bool,
    "post_quantum": bool,
    "allowlisted_subnets": list,
    "allowlisted_domains": list,
    "asn_server_list": bool,
    "loss_connect_protection": bool,
    "server_health_monitor": bool,
    "threat_protection_lite": bool,
    "track_servers": bool,
    "server_history": typing.Union[list, None],
    "plan_renewal_reminder": bool,
    "plan_renewal_data": typing.Union[dict, None],
    "plan_reminder_level": int,
    "monthly_data_usage": typing.Union[dict, None],
    "total_data_usage": typing.Union[dict, None],
    "data_usage_reminder": bool,
    "usage_reminder_level": int,
    "connection_channel": typing.Union[int, None],
    "data_encrypted": bool,
    "check_for_updates": bool,
    "beta_updates": bool,
    "debug_mode": bool
}
session_data = {
    "connected": False,
    "connection_text": "Not Connected",
    "server": None,
    "current_load": None,
    "server_health": "Good",
    "session_time": 0,
    "exact_connect": None,
    "post_quantum": False,
    "pq_version": None,
    "protocol": None,
    "protocol_transport": None,
    "download_data_usage": "0.00 B",
    "upload_data_usage": "0.00 B"
}
def clear_pq_state():
    active_pq_state.update({"active": False, "pq_secret": None, "wg_secret": None, "wg_public": None, "server_public": None, "server_public_b64": "", "pq_shared": None, "version": 1, "last_rekey": 0.0, "last_ok_rekey": 0.0, "fail_count": 0, "rekeyed_handshake_ts": None, "rekey_retry_after": 0.0, "rekeyed_in_cycle": False})
full_files = False
pystray_icon = None
stop_app = False
add_data_count = 0
version = "1.5.0u"
current_icon_name = "app_icon.ico"
tray_ready = threading.Event()
icon_lock = threading.Lock()
cached_asn_data = {"loaded": False, "starts": array.array("I"), "ends": array.array("I"), "name_ids": array.array("I"), "unique_names": []}
server_asn_map = {}
server_asn_map_loaded = False
server_cache_mem = {"mtime": 0.0, "servers": []}
tk_root = None
Icon = WinTray.Icon
MenuItem = WinTray.MenuItem
server_filter = "&filters[servers.status]=online&fields[servers.id]&fields[servers.name]&fields[servers.hostname]&fields[servers.station]&fields[servers.status]&fields[servers.load]&fields[servers.created_at]&fields[servers.groups.id]&fields[servers.groups.title]&fields[servers.technologies.id]&fields[servers.technologies.metadata]&fields[servers.technologies.pivot.status]&fields[servers.specifications.identifier]&fields[servers.specifications.values.value]&fields[servers.locations.country.id]&fields[servers.locations.country.name]&fields[servers.locations.country.code]&fields[servers.locations.country.city.id]&fields[servers.locations.country.city.name]&fields[servers.locations.country.city.latitude]&fields[servers.locations.country.city.longitude]&fields[servers.locations.country.city.hub_score]&fields[servers.ips]"
def systemMessage(message: str): terminal.print_ansi(message, PyKits.Terminal.hex_to_ansi("#3E5FFF"))
def mainMessage(message: str): terminal.print_ansi(message, 15)
def errorMessage(message: str, title: str="Uh oh!"): 
    terminal.print_ansi(message, 9)
    message = message[:256]
    if config_data.get("notifications", True) and pystray_icon: notification(title, message)
    elif tk_root:
        if title == "": title = "NordWireConnect"
        elif title != "NordWireConnect": title = f"NordWireConnect: {title}"
        def a(): messagebox.showerror(title, message)
        tk_root.after(0, a)
def warnMessage(message: str): terminal.print_ansi(message, 11)
def successMessage(message: str): terminal.print_ansi(message, 10)
def successMessageBox(message: str, title: str="Success!"):
    message = message[:256]
    if config_data.get("notifications", True) and pystray_icon: notification(title, message)
    elif tk_root:
        if title == "": title = "NordWireConnect"
        elif title != "NordWireConnect": title = f"NordWireConnect: {title}"
        def a(): messagebox.showinfo(title, message)
        tk_root.after(0, a)
def prune_old_logs(log_path: str, prefix: str, keep: int=15):
    try:
        entries = [os.path.join(log_path, f) for f in os.listdir(log_path) if f.startswith(prefix) and f.endswith(".log")]
        if len(entries) > keep:
            entries.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            for stale in entries[keep:]:
                try: os.remove(stale)
                except Exception: pass
    except Exception: pass
def write_json_atomic(path: str, data: typing.Any, indent: typing.Optional[int]=None):
    tmp_path = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8") as f: json.dump(data, f, indent=indent, separators=(",", ":") if indent is None else None)
        for attempt in range(3):
            try: os.replace(tmp_path, path); return
            except PermissionError:
                if attempt == 2: raise
                time.sleep(0.03)
    finally:
        if os.path.exists(tmp_path):
            try: os.remove(tmp_path)
            except Exception: pass
def parse_version_key(ver: str) -> tuple:
    if not ver: return ((0, 0, 0), 1, "")
    m = re.match(r"^\s*v?(\d+(?:\.\d+)*)([a-zA-Z0-9._\-]*)\s*$", str(ver))
    if not m: return ((0, 0, 0), 1, str(ver))
    nums = tuple(int(x) for x in m.group(1).split("."))
    while len(nums) < 3: nums = nums + (0,)
    suffix = m.group(2) or ""
    return (nums, 0 if suffix else 1, suffix)
def is_newer_version(candidate: str, current: str) -> bool: return parse_version_key(candidate) > parse_version_key(current)
def trace(e: Exception):
    if not debug_mode: return str(e)
    _, tb_v, tb_b = sys.exc_info()
    tb_lines = traceback.extract_tb(tb_b)
    lines = []
    lines.append(PyKits.Terminal.foreground("Traceback (most recent call last):", color="Magenta", bright=True))
    for fn, ln, f, tx in tb_lines:
        fn_c = PyKits.Terminal.foreground(fn, color="Magenta", bright=True)
        ln_c = PyKits.Terminal.foreground(str(ln), color="Magenta", bright=True)
        f_c = PyKits.Terminal.foreground(f, color="Magenta", bright=True)
        lines.append(f"  File {fn_c}, line {ln_c}, in {f_c}")
        if tx: lines.append(f"    {tx}")
    exc_t = PyKits.Terminal.foreground(PyKits.Terminal.bold(f"{type(tb_v).__name__}:"), color="Magenta", bright=True)
    exc_m = PyKits.Terminal.foreground(str(tb_v), color="Magenta", bright=False)
    lines.append(f"{exc_t} {exc_m}")
    return "\n".join(lines)
def _rebind_terminal_streams():
    global terminal
    if not app_logger: return
    terminal = PyKits.Terminal(logger=app_logger, log_level=logging.INFO)
    err_terminal = PyKits.Terminal(logger=app_logger, log_level=logging.ERROR)
    terminal.inject_stdout()
    err_terminal.inject_stderr()
def read_early_debug_mode() -> bool:
    if "--debug" in sys.argv or os.environ.get("NWC_DEBUG") == "1": return True
    config_path = os.path.join(app_data_path, "ConnectConfig.json")
    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f: data = json.load(f)
            return bool(data.get("debug_mode", False))
        except Exception: pass
    return False
def setup_logging():
    global terminal, app_logger
    handler_name = "Main"
    log_path = os.path.join(app_data_path, "Logs")
    if not os.path.exists(log_path): os.makedirs(log_path, mode=511)
    prune_old_logs(log_path, f"NordWireConnect_{handler_name}_", keep=15)
    generated_file_name = f"NordWireConnect_{handler_name}_{datetime.datetime.now().strftime('%B_%d_%Y_%H_%M_%S_%f')}.log"
    if hasattr(sys.stdout, "reconfigure"):
        try: sys.stdout.reconfigure(encoding="utf-8")
        except Exception: pass
    logger = logging.getLogger()
    logger.setLevel(logging.DEBUG)
    file_handler = logging.FileHandler(os.path.join(log_path, generated_file_name), encoding="utf-8")
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    logger.addHandler(file_handler)
    app_logger = logger
    _rebind_terminal_streams()
    System.systemMessage = systemMessage
    System.mainMessage = mainMessage
    System.successMessage = successMessage
    System.warnMessage = warnMessage 
    System.successMessageBox = successMessageBox
    System.errorMessage = errorMessage
def addToThread(function: typing.Callable, args: typing.Iterable, connection: bool=False): 
    if connection == False: threading.Thread(target=function, args=args, daemon=True).start()
    else: work_queue.put((function, args))
def unicon(function: typing.Callable, args: typing.Iterable=[]) -> typing.Callable:
    def new_func(icon: Icon=None, item: MenuItem=None): return function(*args)
    return new_func
def get_icon_path(img: str=None) -> str: return img if isinstance(img, str) else ""
getImageObj = get_icon_path
def notification(title: str, message: str):
    def a():
        if pystray_icon: pystray_icon.notify(message, title)
    addToThread(a, ())
def set_icon(img: str):
    global current_icon_name
    with icon_lock:
        current_icon_name = img
        if pystray_icon and tray_ready.is_set():
            pystray_icon.icon = os.path.join(program_files, "Resources", img)
            update_tray()
def needing_state(): system_class.needing_state()
def unneeding_state(): system_class.unneeding_state()
def update_tray():
    if pystray_icon and main_os == "Windows": pystray_icon.update_menu()
def center_tkinter_window(window: tk.Toplevel):
    window.update_idletasks() 
    x = (window.winfo_screenwidth() // 2) - (window.winfo_width() // 2)
    y = (window.winfo_screenheight() // 2) - (window.winfo_height() // 2)
    window.geometry(f"+{x}+{y}")
def apply_win11_theme(win: tk.Misc) -> dict:
    return WinTray.apply_win11_window_theme(win)
class FluentAccentButton(tk.Canvas):
    def __init__(self, parent, text: str="", command=None, colors: dict=None, min_width: int=88, state: str="normal", primary: bool=True, anchor: str="center", fg: str=None, bg_fill: str=None, pal: dict=None):
        self._colors = colors or pal or WinTray.get_win11_palette()
        self._text = str(text or "")
        self._cmd = command
        self._state = str(state or "normal").lower()
        self._primary = bool(primary)
        self._anchor = "w" if anchor == "w" else "center"
        self._fg_override = fg
        self._bg_fill = bg_fill
        self._hover = False
        self._pressed = False
        self._radius = 8 if WinTray.is_win11() else 0
        self._img_cache = {}
        font_spec = self._colors.get("font")
        try:
            font_obj = tkfont.Font(root=parent, font=font_spec) if font_spec else tkfont.Font(root=parent)
            text_width = int(font_obj.measure(self._text))
            line_height = int(font_obj.metrics("linespace"))
        except Exception:
            text_width = len(self._text) * 8
            line_height = 16
        self._bw = max(int(min_width), text_width + 28)
        self._bh = max(30, line_height + 12)
        super().__init__(parent, width=self._bw, height=self._bh, bg=self._colors["bg"], bd=0, highlightthickness=0, takefocus=0)
        self._bg_id = self.create_image(0, 0, anchor="nw")
        tx = 10 if self._anchor == "w" else (self._bw // 2)
        text_kwargs = {"text": self._text, "fill": "#FFFFFF", "anchor": self._anchor}
        if font_spec: text_kwargs["font"] = font_spec
        self._txt_id = self.create_text(tx, self._bh // 2, **text_kwargs)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", self._on_resize)
        self._redraw()
    def _on_resize(self, event):
        if event.width > 4 and event.height > 4 and (event.width != self._bw or event.height != self._bh):
            self._bw = int(event.width)
            self._bh = int(event.height)
            tx = 10 if self._anchor == "w" else (self._bw // 2)
            self.coords(self._txt_id, tx, self._bh // 2)
            self._redraw()
    def _redraw(self):
        if self._primary:
            border_color = None
            if self._state != "normal":
                bg_color = self._colors["btn_bg"]
                fg_color = self._colors["muted"]
            elif self._pressed:
                bg_color = "#005299"
                fg_color = "#FFFFFF"
            elif self._hover:
                bg_color = self._colors["accent_hover"]
                fg_color = "#FFFFFF"
            else:
                bg_color = self._colors["accent"]
                fg_color = "#FFFFFF"
        else:
            border_color = self._colors["border"]
            base_fg = self._fg_override or self._colors["fg"]
            if self._state != "normal":
                bg_color = self._colors["btn_bg"]
                fg_color = self._colors["muted"]
            elif self._pressed:
                bg_color = "#2A2A2A" if self._colors["dark"] else "#E0E0E0"
                fg_color = base_fg
            elif self._hover:
                bg_color = self._colors["btn_hover"]
                fg_color = base_fg
            else:
                bg_color = self._bg_fill or self._colors["btn_bg"]
                fg_color = base_fg
        cache_key = (self._bw, self._bh, bg_color, border_color or "", self._radius)
        img = self._img_cache.get(cache_key)
        if img is None:
            png = WinTray.get_rounded_rect_png(self._bw, self._bh, self._radius, bg_color, border_color=border_color)
            if png:
                try:
                    img = tk.PhotoImage(data=png)
                    self._img_cache[cache_key] = img
                except Exception: img = None
        if img is not None: self.itemconfig(self._bg_id, image=img)
        self.itemconfig(self._txt_id, text=self._text, fill=fg_color)
    def _on_enter(self, _e):
        if self._state == "normal":
            self._hover = True
            self._redraw()
    def _on_leave(self, _e):
        self._hover = False
        self._pressed = False
        self._redraw()
    def _on_press(self, _e):
        if self._state == "normal":
            self._pressed = True
            self._redraw()
    def _on_release(self, event):
        was_pressed = self._pressed
        self._pressed = False
        inside = (0 <= event.x <= self._bw and 0 <= event.y <= self._bh)
        self._hover = bool(inside and self._state == "normal")
        self._redraw()
        if was_pressed and inside and self._state == "normal" and callable(self._cmd): self._cmd()
    def configure(self, cnf=None, **kw):
        rem = {}
        for k, v in (cnf or {}).items(): kw.setdefault(k, v)
        for k, v in kw.items():
            if k == "state": self._state = str(v or "normal").lower()
            elif k == "command": self._cmd = v
            elif k == "text": self._text = str(v or "")
            elif k == "fg": self._fg_override = v
            elif k == "bg": self._bg_fill = v
            else: rem[k] = v
        res = super().configure(**rem) if rem else None
        if any(k in kw for k in ("state", "text", "fg", "bg")): self._redraw()
        return res
    config = configure
def create_button(parent, text: str="", command=None, colors: dict=None, min_width: int=88, state: str="normal", primary: bool=False, anchor: str="center", fg: str=None, bg_fill: str=None, pal: dict=None):
    return FluentAccentButton(parent, text=text, command=command, colors=colors or pal, min_width=min_width, state=state, primary=primary, anchor=anchor, fg=fg, bg_fill=bg_fill)
def create_accent_button(parent, text: str="", command=None, colors: dict=None, min_width: int=88, state: str="normal", pal: dict=None):
    return create_button(parent, text=text, command=command, colors=colors or pal, min_width=min_width, state=state, primary=True)
class FluentMessageBox:
    @staticmethod
    def _render_modal(title: str="", message: str="", icon: str="info", yes_no: bool=False):
        if tk_root is None:
            if yes_no: return bool(tk_messagebox.askyesno(title, message, icon=icon))
            if icon == "error": return tk_messagebox.showerror(title, message)
            if icon == "warning": return tk_messagebox.showwarning(title, message)
            return tk_messagebox.showinfo(title, message)
        def show_dialog():
            title_str = str(title or "NordWireConnect")
            win = tk.Toplevel()
            win.title(title_str)
            win.resizable(False, False)
            win.attributes("-topmost", True)
            win.minsize(min(500, max(360, len(title_str) * 9 + 140)), 0)
            apply_window_icon(win, False)
            colors = apply_win11_theme(win)
            font_args = {"font": colors["font"]} if colors.get("font") else {}
            res = {"value": False if yes_no else "ok"}
            outer = tk.Frame(win, padx=16, pady=14, bg=colors["bg"])
            outer.pack(fill="both", expand=True)
            row = tk.Frame(outer, bg=colors["bg"])
            row.pack(fill="x")
            icon_key = "question" if (yes_no and not icon) else str(icon or "info").lower()
            png = WinTray.get_stock_icon_png(icon_key)
            if png:
                try:
                    img = tk.PhotoImage(data=png)
                    win._dlg_icon_img = img
                    tk.Label(row, image=img, bg=colors["bg"], bd=0).pack(side="left", anchor="n", padx=(0, 12), pady=(2, 0))
                except Exception: pass
            tk.Label(row, text=str(message or ""), anchor="w", justify="left", wraplength=400, bg=colors["bg"], fg=colors["fg"], **font_args).pack(side="left", fill="both", expand=True)
            btns = tk.Frame(outer, bg=colors["bg"])
            btns.pack(fill="x", pady=(14, 0))
            def pick_value(val):
                res["value"] = val
                win.destroy()
            if yes_no:
                create_button(btns, text="No", command=lambda: pick_value(False), colors=colors, min_width=88, primary=False).pack(side="right", padx=(6, 0))
                create_accent_button(btns, text="Yes", command=lambda: pick_value(True), colors=colors, min_width=88).pack(side="right")
                win.bind("<Return>", lambda event: pick_value(True))
                win.bind("<Escape>", lambda event: pick_value(False))
                win.protocol("WM_DELETE_WINDOW", lambda: pick_value(False))
            else:
                create_accent_button(btns, text="OK", command=lambda: pick_value("ok"), colors=colors, min_width=88).pack(side="right")
                win.bind("<Return>", lambda event: pick_value("ok"))
                win.bind("<Escape>", lambda event: pick_value("ok"))
                win.protocol("WM_DELETE_WINDOW", lambda: pick_value("ok"))
            center_tkinter_window(win)
            try: win.focus_force()
            except Exception: pass
            win.grab_set()
            win.wait_window()
            return res["value"]
        if threading.current_thread() is threading.main_thread():
            return show_dialog()
        done = threading.Event()
        box = {"val": False if yes_no else "ok"}
        def run_on_main():
            try: box["val"] = show_dialog()
            except Exception: pass
            finally: done.set()
        try:
            tk_root.after(0, run_on_main)
            done.wait(timeout=120.0)
        except Exception: pass
        return box["val"]
    @staticmethod
    def showinfo(title: str="", message: str="", icon: str="info", **_):
        return FluentMessageBox._render_modal(title=title, message=message, icon=icon, yes_no=False)
    @staticmethod
    def showwarning(title: str="", message: str="", icon: str="warning", **_):
        return FluentMessageBox._render_modal(title=title, message=message, icon=icon, yes_no=False)
    @staticmethod
    def showerror(title: str="", message: str="", icon: str="error", **_):
        return FluentMessageBox._render_modal(title=title, message=message, icon=icon, yes_no=False)
    @staticmethod
    def askyesno(title: str="", message: str="", icon: str="question", **_):
        return bool(FluentMessageBox._render_modal(title=title, message=message, icon=icon, yes_no=True))
messagebox = FluentMessageBox
def apply_window_icon(win: tk.Misc, default: bool=False):
    for base in (program_files, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))):
        p = os.path.join(base, "Resources", "app_icon.png")
        if os.path.exists(p):
            try:
                img = tk.PhotoImage(file=p)
                win._icon_img = img
                win.iconphoto(default, img)
                return
            except Exception: pass
def encrypt_data(key_name: str, data: str) -> str: return system_class.encrypt_data(key_name, data)
def decode_data(key_name: str, encrypted: str) -> str: return system_class.decrypt_data(key_name, encrypted)
def get_current_time() -> datetime.datetime: return datetime.datetime.now(tz=datetime.timezone.utc)
def convert_to_local(datetime: datetime.datetime) -> datetime.datetime: return datetime.astimezone()
def ipv4_to_int(ip: str) -> int: return int.from_bytes(socket.inet_aton(ip), "big")
def session_data_modified():
    try: write_json_atomic(os.path.join(app_data_path, "NordSessionData.json"), session_data, indent=4)
    except Exception: pass
def convert_nordtime_to_datetime(time_str: str) -> typing.Optional[datetime.datetime]:
    if not time_str or not isinstance(time_str, str) or time_str.startswith("0000-"): return None
    try: return datetime.datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S").replace(tzinfo=datetime.timezone.utc)
    except Exception: return None
def send_command(cmd: str, args: dict=None, timeout: float=20.0) -> dict: 
    payload = {"cmd": cmd}
    if args: payload.update(args)
    res = nord_socket.request("NordWireConnectCommands", payload, timeout=timeout)
    if not isinstance(res, dict): return {}
    return res
def format_seconds(seconds: int) -> str:
    seconds = int(seconds)
    days, remaining_seconds = divmod(seconds, 86400)
    hours, remaining_seconds = divmod(remaining_seconds, 3600)
    minutes, seconds = divmod(remaining_seconds, 60)
    return f"{days:02d}:{hours:02d}:{minutes:02d}:{seconds:02d}"
def format_wireguard_bytes(n: int) -> str:
    for unit in ("B", "KiB", "MiB", "GiB", "TiB", "PiB"):
        if abs(n) < 1024: return f"{n:.2f} {unit}"
        n /= 1024
    return f"{n:.2f} PiB"
def parse_wireguard_bytes(s: str) -> int:
    units = {"B": 0, "KiB": 1, "MiB": 2, "GiB": 3, "TiB": 4, "PiB": 5}
    value, unit = s.split()
    return int(float(value) * (1024 ** units[unit]))
def mark_not_connected():
    clear_pq_state()
    session_data["session_time"] = 0
    session_data["connection_text"] = "Not Connected"
    session_data["connected"] = False
    session_data["server"] = None
    session_data["current_load"] = None
    session_data["server_health"] = "Good"
    session_data["post_quantum"] = False
    session_data["pq_version"] = None
    session_data["protocol"] = None
    session_data["protocol_transport"] = None
    session_data["download_data_usage"] = "0.00 B"
    session_data["upload_data_usage"] = "0.00 B"
    session_data_modified()
    update_tray()
def load_configuration():
    global config_data
    config_path = os.path.join(app_data_path, "ConnectConfig.json")
    if os.path.exists(config_path):
        with open(config_path, "r", encoding="utf-8") as f: temp_conf = json.load(f)
        if not isinstance(temp_conf, dict): return
        for k, v in temp_conf.items():
            allowed_type = config_data_type_allowed.get(k)
            if allowed_type is not None and isinstance(v, allowed_type) and not (isinstance(v, bool) and allowed_type is not bool): config_data[k] = v
        if "load_swap_threshold" in temp_conf and isinstance(temp_conf["load_swap_threshold"], int) and not isinstance(temp_conf["load_swap_threshold"], bool): config_data["load_swapping_threshold"] = temp_conf["load_swap_threshold"]
        if config_data.get("protocol") not in valid_vpn_protocols: config_data["protocol"] = "auto"
        if config_data.get("server_group") not in nord_server_groups: config_data["server_group"] = "all"
        ka = config_data.get("persistent_keepalive")
        if isinstance(ka, bool) or not isinstance(ka, int) or not (1 <= ka <= 999): config_data["persistent_keepalive"] = 25
        m_v = config_data.get("mtu")
        if m_v is not None and (isinstance(m_v, bool) or not isinstance(m_v, int) or not (1280 <= m_v <= 1500)): config_data["mtu"] = None
        ls_v = config_data.get("load_swapping_threshold")
        if isinstance(ls_v, bool) or not isinstance(ls_v, int) or not (0 <= ls_v <= 100): config_data["load_swapping_threshold"] = 50
        ch_v = config_data.get("connection_channel")
        if ch_v is not None and (isinstance(ch_v, bool) or not isinstance(ch_v, int) or not (1 <= ch_v <= 10)): config_data["connection_channel"] = None
        pr_v = config_data.get("plan_reminder_level")
        if isinstance(pr_v, bool) or not isinstance(pr_v, int) or not (0 <= pr_v <= 6): config_data["plan_reminder_level"] = 5
        ur_v = config_data.get("usage_reminder_level")
        if isinstance(ur_v, bool) or not isinstance(ur_v, int) or not (0 <= ur_v <= 8): config_data["usage_reminder_level"] = 3
        if config_data.get("data_encrypted") == False:
            for k in ["access_token", "openvpn_username", "openvpn_password"]:
                val = config_data.get(k)
                if type(val) is str and val:
                    try:
                        dec = decode_data(k, val)
                        if not dec or dec == val: config_data[k] = encrypt_data(k, val)
                    except Exception: config_data[k] = encrypt_data(k, val)
            config_data["data_encrypted"] = True
            save_configuration()
def save_configuration(quiet: bool=False):
    if not quiet: mainMessage("Saving configuration..")
    write_json_atomic(os.path.join(app_data_path, "ConnectConfig.json"), config_data, indent=4)
def check_load_swapping(): return config_data.get("load_swapping", False) == True
def check_auto_connect(): return config_data.get("auto_connect", True) == True
def check_notifications(): return config_data.get("notifications", True) == True
def check_server_list(): return config_data.get("optimize_server_list", False) == True
def check_asn_server_list(): return config_data.get("asn_server_list", False) == True
def check_autoupdates(): return config_data.get("check_for_updates", True) == True
def check_split_lan_routing(): return config_data.get("split_lan_routing", False) == True
def check_loss_connect_protection(): return config_data.get("loss_connect_protection", True) == True
def check_plan_renewal_reminder(): return config_data.get("plan_renewal_reminder", True) == True
def check_data_usage_reminder(): return config_data.get("data_usage_reminder", False) == True
def check_beta_updates(): return config_data.get("beta_updates", False) == True
def check_debug_mode(): return bool(debug_mode)
def check_track_servers(): return config_data.get("track_servers", False) == True
def check_reminder_level(level_index): return config_data.get("plan_reminder_level", 5) == level_index
def check_usage_level(level_index): return config_data.get("usage_reminder_level", 3) == level_index
def check_threat_protection_lite(): return config_data.get("threat_protection_lite", False) == True
def check_routing_leak_protection(): return config_data.get("routing_leak_protection", True) == True
def check_dns_ip_cache_fallback(): return config_data.get("dns_ip_cache_fallback", True) == True
def check_instant_reject_ipv6(): return config_data.get("instant_reject_ipv6", True) == True
def check_post_quantum(): return config_data.get("post_quantum", True) == True
def check_server_health_monitor(): return config_data.get("server_health_monitor", True) == True
def check_server_group(group_key: str): return config_data.get("server_group", "all") == group_key
def check_protocol(proto_key: str): return (config_data.get("protocol") or "auto") == proto_key
def ask_yes_no_sync(title: str, message: str) -> bool:
    if not tk_root: return False
    done = threading.Event()
    res = {"val": False}
    def _ask():
        try: res["val"] = bool(messagebox.askyesno(title, message, icon="question"))
        except Exception: res["val"] = False
        finally: done.set()
    try:
        tk_root.after(0, _ask)
        done.wait(timeout=120.0)
        return res["val"]
    except Exception: return False
