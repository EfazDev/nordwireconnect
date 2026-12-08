"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import time
import typing
import logging
import datetime
import win32ts # type: ignore
import win32api # type: ignore
import win32con # type: ignore
import threading
import subprocess
import win32event # type: ignore
import win32process # type: ignore
import win32profile # type: ignore
import win32service # type: ignore
import servicemanager # type: ignore
import win32serviceutil # type: ignore
from Modules import PyKits, System
from Modules.Service import TunnelConfig, ServiceNetwork

# Variables
program_files = TunnelConfig.program_files
app_install_dir = TunnelConfig.app_install_dir
nordwireconnect_location = os.path.join(app_install_dir, "NordWireConnect.exe")
wireguard_location = os.path.join(System.get_program_files_dir(), "WireGuard")
version = "1.5.0u"
windows_service = System.WindowsInterface()
_is_compiled = bool(getattr(sys, "frozen", False) or "__compiled__" in globals())
_allowed_ui_paths = [nordwireconnect_location] + ([] if _is_compiled else [os.path.abspath(sys.executable)])
nord_socket = System.SecureIPCServer(allowed_exe_paths=_allowed_ui_paths)
terminal = PyKits.Terminal()
quiet_commands = {"wireguard-check", "tunnel-stats", "data-usage", "connection-status", "active-tunnel-meta"}
mutating_commands = {"end-wireguard", "set-nrpt-dns-lock", "set-tunnel-mtu", "set-tunnel-psk", "set-ipv6-instant-reject", "clear-tunnel-conf", "end-wireguard-installer", "uninstall-wire-tunnel", "install-wire-tunnel", "install-openvpn-tunnel", "combined-disconnect", "reinstall-wire-tunnel", "combined-end-wireguard", "unbrick-adapter"}

# Logging
def info(message: str):
    try: servicemanager.LogInfoMsg(message)
    except Exception: pass
    mainMessage(message)
def error(message: str):
    try: servicemanager.LogErrorMsg(message)
    except Exception: pass
    errorMessage(message)
def warn(message: str):
    try: servicemanager.LogWarningMsg(message)
    except Exception: pass
    warnMessage(message)
def systemMessage(message: str): terminal.print_ansi(message, PyKits.Terminal.hex_to_ansi("#3E5FFF"))
def mainMessage(message: str): terminal.print_ansi(message, 15)
def errorMessage(message: str, title: str="Uh oh!"): terminal.print_ansi(message, 9)
def warnMessage(message: str): terminal.print_ansi(message, 11)
def successMessage(message: str): terminal.print_ansi(message, 10)
def prune_old_logs(log_path: str, prefix: str, keep: int=15):
    try:
        entries = [os.path.join(log_path, f) for f in os.listdir(log_path) if f.startswith(prefix) and f.endswith(".log") and not System.is_reparse_point(os.path.join(log_path, f))]
        if len(entries) > keep:
            entries.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            for stale in entries[keep:]:
                try:
                    if not System.is_reparse_point(stale): os.remove(stale)
                except Exception: pass
    except Exception: pass
def setup_logging():
    global terminal
    handler_name = "Service"
    log_path = os.path.join(app_install_dir, "Logs")
    if System.is_reparse_point(app_install_dir) or System.is_reparse_point(log_path): return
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
    terminal = PyKits.Terminal(logger=logger, log_level=logging.INFO)
    err_terminal = PyKits.Terminal(logger=logger, log_level=logging.ERROR)
    terminal.inject_stdout()
    err_terminal.inject_stderr()
    System.systemMessage, System.mainMessage, System.successMessage, System.warnMessage, System.errorMessage = systemMessage, mainMessage, successMessage, warnMessage, errorMessage
def shell_run(cmd: typing.Union[str, list]) -> subprocess.CompletedProcess[str]:
    result = System.shell_run(cmd)
    if result.returncode != 0: error(f"Command failed ({cmd}): {(result.stderr or '').strip()}")
    return result

# Service Class
class NordWireConnectService(win32serviceutil.ServiceFramework):
    _svc_name_ = "NordWireConnectService"
    _svc_display_name_ = "NordWireConnectService"
    _svc_description_ = "Handles NordWireConnect with UI Handling, Background Tasks and WireGuard Management!"
    _svc_controls_accepted_ = win32service.SERVICE_ACCEPT_STOP | win32service.SERVICE_ACCEPT_POWEREVENT | win32service.SERVICE_ACCEPT_SESSIONCHANGE
    def __init__(self, args):
        super().__init__(args)
        self.stop_event = win32event.CreateEvent(None, 0, 0, None)
        self.ui_running = False
        self.ui_process_handle = None
        self.last_session_id = None
        self.connected_tunnel = None
        self.active_protocol = None
        self.ovpn_proc = None
        self.ovpn_exit_event = None
        self.ovpn_connected = False
        self.ovpn_auth_failed = False
        self.ovpn_meta = {"dns": None, "mtu": None}
        self.ovpn_last_lines = []
        self.prevent_opening = False
        self.last_unbrick_time = 0.0
        self.last_resume_time = 0.0
        self.resume_ui_after = 0.0
        self.cmd_lock = threading.RLock()
        self._command_handlers = {
            "end-wireguard": self._cmd_end_wireguard,
            "ui-opening": self._cmd_ui_opening,
            "ui-closing": self._cmd_ui_closing,
            "service-version": self._cmd_service_version,
            "set-nrpt-dns-lock": self._cmd_set_nrpt_dns_lock,
            "set-tunnel-mtu": self._cmd_set_tunnel_mtu,
            "set-tunnel-psk": self._cmd_set_tunnel_psk,
            "set-ipv6-instant-reject": self._cmd_set_ipv6_instant_reject,
            "active-tunnel-meta": self._cmd_active_tunnel_meta,
            "clear-tunnel-conf": self._cmd_clear_tunnel_conf,
            "end-wireguard-installer": self._cmd_end_wireguard_installer,
            "uninstall-wire-tunnel": self._cmd_uninstall_wire_tunnel,
            "install-wire-tunnel": lambda c: self._install_or_reinstall_wireguard(c, reinstall=False),
            "reinstall-wire-tunnel": lambda c: self._install_or_reinstall_wireguard(c, reinstall=True),
            "install-openvpn-tunnel": self._cmd_install_openvpn_tunnel,
            "combined-disconnect": self._cmd_combined_disconnect,
            "combined-end-wireguard": self._cmd_combined_end_wireguard,
            "tunnel-stats": self._cmd_tunnel_stats,
            "data-usage": self._cmd_data_usage,
            "unbrick-adapter": self._cmd_unbrick_adapter,
            "wireguard-check": self._cmd_wireguard_check,
            "connection-status": self._cmd_connection_status,
        }
    def close_ui_handle(self):
        if self.ui_process_handle:
            try: win32api.CloseHandle(self.ui_process_handle)
            except Exception: pass
            self.ui_process_handle = None
    def SvcStop(self):
        self.ReportServiceStatus(win32service.SERVICE_STOP_PENDING)
        self.stop_openvpn_tunnel()
        self.close_ui_handle()
        win32event.SetEvent(self.stop_event)
    def SvcDoRun(self):
        info("NordWireConnect service starting")
        self.ReportServiceStatus(win32service.SERVICE_RUNNING)
        ServiceNetwork.cleanup_orphaned_openvpn(windows_service, kill_pid=True)
        TunnelConfig.secure_delete_file(TunnelConfig.secure_ovpn_auth_path)
        for stale_path in (TunnelConfig.secure_ovpn_conf_path, TunnelConfig.secure_ovpn_status_path):
            if os.path.isfile(stale_path) and not System.is_reparse_point(stale_path):
                try: os.remove(stale_path)
                except Exception: pass
        if windows_service.get_service_state("WireGuardTunnel$NordWireConnect") != win32service.SERVICE_RUNNING:
            ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
            ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=False)
        nord_socket.subscribe("NordWireConnectCommands", self.handle_command)
        nord_socket.listen()
        while True:
            if win32event.WaitForSingleObject(self.stop_event, 2000) == win32event.WAIT_OBJECT_0: break
            self.ensure_ui_running()
        nord_socket.close()
    def SvcOtherEx(self, control: int, event_type: int, data):
        if control == win32service.SERVICE_CONTROL_POWEREVENT:
            if event_type == win32con.PBT_APMSUSPEND:
                info("System suspending")
                self.ui_running = False
            elif event_type in (win32con.PBT_APMRESUMEAUTOMATIC, win32con.PBT_APMRESUMECRITICAL):
                info("System resumed")
                now = time.monotonic()
                self.last_resume_time = now
                self.resume_ui_after = now + 5.0
                self.ui_running = False
    def is_openvpn_running(self) -> bool:
        proc = self.ovpn_proc
        return bool(proc is not None and proc.poll() is None)
    def stop_openvpn_tunnel(self):
        proc = self.ovpn_proc
        self.ovpn_proc = None
        exit_event = self.ovpn_exit_event
        self.ovpn_exit_event = None
        if exit_event is not None:
            try:
                try: win32event.SetEvent(exit_event)
                except Exception: pass
                if proc is not None and proc.poll() is None:
                    try: proc.wait(timeout=3.0)
                    except Exception: pass
            finally:
                try: win32api.CloseHandle(exit_event)
                except Exception: pass
        if proc is not None and proc.poll() is None:
            try: proc.terminate()
            except Exception: pass
            try: proc.wait(timeout=2.0)
            except Exception:
                try: proc.kill()
                except Exception: pass
                try: proc.wait(timeout=2.0)
                except Exception: pass
        TunnelConfig.secure_delete_file(TunnelConfig.secure_ovpn_auth_path)
        for runtime_path in (TunnelConfig.secure_ovpn_conf_path, TunnelConfig.secure_ovpn_status_path):
            if os.path.isfile(runtime_path) and not System.is_reparse_point(runtime_path):
                try: os.remove(runtime_path)
                except Exception: pass
        ServiceNetwork.cleanup_orphaned_openvpn(windows_service, kill_pid=(proc is None))
        self.ovpn_connected = False
        self.ovpn_auth_failed = False
        self.ovpn_meta = {"dns": None, "mtu": None}
        self.ovpn_last_lines = []
        if self.active_protocol == "openvpn":
            self.active_protocol = None
            if self.connected_tunnel == "NordWireConnect": self.connected_tunnel = None
    def get_openvpn_stats(self) -> dict:
        running = self.is_openvpn_running()
        rx, tx = 0, 0
        if running and os.path.isfile(TunnelConfig.secure_ovpn_status_path) and not System.is_reparse_point(TunnelConfig.secure_ovpn_status_path):
            try:
                with open(TunnelConfig.secure_ovpn_status_path, "r", encoding="utf-8", errors="replace") as status_file: rx, tx = TunnelConfig.parse_openvpn_status(status_file.read())
            except Exception: pass
        connected = bool(running and self.ovpn_connected)
        return {"suc": True, "service_running": running, "active": connected, "has_handshake": connected, "handshake_age": 0.0 if connected else None, "rx_bytes": rx, "tx_bytes": tx, "protocol": "openvpn", "auth_failed": self.ovpn_auth_failed}
    def _active_tunnel_stats(self) -> dict:
        if self.is_openvpn_running(): return self.get_openvpn_stats()
        stats = ServiceNetwork.get_tunnel_stats(windows_service, "NordWireConnect")
        stats["protocol"] = "wireguard"
        return stats
    def _read_openvpn_output(self, proc):
        try:
            if not proc.stdout: return
            for raw_line in iter(proc.stdout.readline, ""):
                line = raw_line.strip()
                if not line: continue
                line_cap = line[:240]
                self.ovpn_last_lines.append(line_cap)
                if len(self.ovpn_last_lines) > 25: self.ovpn_last_lines.pop(0)
                if "Initialization Sequence Completed" in line:
                    self.ovpn_connected = True
                    info(f"OpenVPN: {line_cap}")
                elif "AUTH_FAILED" in line: self.ovpn_auth_failed = True
                low_line = line.lower()
                if any(token in low_line for token in ("error", "fatal", "failed", "options error")): warn(f"OpenVPN: {line_cap}")
        except Exception: pass
    def handle_command(self, command_info: dict) -> dict:
        cmd = str(command_info.get("cmd") or "") if isinstance(command_info, dict) else ""
        if cmd in mutating_commands:
            with self.cmd_lock: return self._dispatch_command(command_info)
        return self._dispatch_command(command_info)
    def _dispatch_command(self, command_info: dict) -> dict:
        cmd = "<unknown>"
        try:
            if not isinstance(command_info, dict): return {"suc": False, "res": "1"}
            cmd = str(command_info.get("cmd") or "")
            if cmd not in quiet_commands: info(f"Received command: {cmd}")
            handler = self._command_handlers.get(cmd)
            if handler is not None: return handler(command_info)
        except Exception as e: error(f"Failed running command ({cmd}): {repr(e)}")
        return {"suc": False, "res": "1"}
    def _cmd_end_wireguard(self, command_info: dict) -> dict:
        self.stop_openvpn_tunnel()
        ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
        ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=True)
        return windows_service._end_wireguard(self)
    def _cmd_ui_opening(self, command_info: dict) -> dict: self.prevent_opening = False; return {"suc": True}
    def _cmd_ui_closing(self, command_info: dict) -> dict: self.prevent_opening = True; return {"suc": True}
    def _cmd_service_version(self, command_info: dict) -> dict: return {"suc": True, "version": version}
    def _cmd_set_nrpt_dns_lock(self, command_info: dict) -> dict:
        enabled = bool(command_info.get("enabled", False))
        wg_up = windows_service.get_service_state("WireGuardTunnel$NordWireConnect") == win32service.SERVICE_RUNNING
        if enabled and not wg_up and not self.is_openvpn_running(): return {"suc": False, "res": "Tunnel not active"}
        return {"suc": ServiceNetwork.set_nrpt_dns_lock(enabled, command_info.get("dns_servers"), flush_dns=True)}
    def _cmd_set_tunnel_mtu(self, command_info: dict) -> dict:
        raw_mtu = command_info.get("mtu")
        if isinstance(raw_mtu, bool): return {"suc": False}
        try: mtu_int = int(raw_mtu)
        except Exception: return {"suc": False}
        return {"suc": ServiceNetwork.set_tunnel_mtu(mtu_int, "NordWireConnect")}
    def _cmd_set_tunnel_psk(self, command_info: dict) -> dict:
        return {"suc": ServiceNetwork.set_tunnel_psk(windows_service, command_info.get("public_key"), command_info.get("preshared_key"), "NordWireConnect")}
    def _cmd_set_ipv6_instant_reject(self, command_info: dict) -> dict:
        return {"suc": ServiceNetwork.set_ipv6_instant_reject(bool(command_info.get("enabled", False)), bool(command_info.get("split_lan", False)), command_info.get("reject_ipv6_cidrs"), flush_dns=True)}
    def _cmd_active_tunnel_meta(self, command_info: dict) -> dict:
        if self.is_openvpn_running(): return {"suc": True, "dns": self.ovpn_meta.get("dns"), "mtu": None, "protocol": "openvpn"}
        meta = TunnelConfig.read_active_tunnel_meta()
        return {"suc": True, "dns": meta.get("dns"), "mtu": meta.get("mtu"), "protocol": "wireguard"}
    def _cmd_clear_tunnel_conf(self, command_info: dict) -> dict:
        if windows_service.get_service_state("WireGuardTunnel$NordWireConnect") == win32service.SERVICE_RUNNING or self.is_openvpn_running(): return {"suc": False, "res": "Tunnel is currently active"}
        if os.path.isfile(TunnelConfig.secure_conf_path):
            try: os.remove(TunnelConfig.secure_conf_path)
            except Exception: return {"suc": False}
        TunnelConfig.secure_delete_file(TunnelConfig.secure_ovpn_auth_path)
        for runtime_path in (TunnelConfig.secure_ovpn_conf_path, TunnelConfig.secure_ovpn_status_path):
            if os.path.isfile(runtime_path) and not System.is_reparse_point(runtime_path):
                try: os.remove(runtime_path)
                except Exception: pass
        return {"suc": True}
    def _cmd_end_wireguard_installer(self, command_info: dict) -> dict: return windows_service._end_wireguard_installer()
    def _cmd_uninstall_wire_tunnel(self, command_info: dict) -> dict:
        service_name = "NordWireConnect"
        self.stop_openvpn_tunnel()
        remove = windows_service.uninstall_wireguard_service(service_name)
        if self.connected_tunnel == service_name: self.connected_tunnel = None
        self.active_protocol = None
        ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
        ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=False)
        return {"suc": remove.returncode == 0, "res": remove.returncode}
    def _install_or_reinstall_wireguard(self, command_info: dict, reinstall: bool=False) -> dict:
        self.handle_command({"cmd": "unbrick-adapter"})
        self.stop_openvpn_tunnel()
        tunnel_cfg = command_info.get("tunnel_config")
        if not isinstance(tunnel_cfg, dict): return {"suc": False, "res": "Structured tunnel_config required"}
        try: conf_text, conf_meta = TunnelConfig.build_validated_wireguard_conf(tunnel_cfg)
        except Exception as e: return {"suc": False, "res": f"Invalid tunnel config: {e}"}
        TunnelConfig.write_secure_tunnel_conf(conf_text)
        add = windows_service.reinstall_wireguard_service("NordWireConnect", TunnelConfig.secure_conf_path) if reinstall else windows_service.install_wireguard_service(TunnelConfig.secure_conf_path)
        if add.returncode != 0:
            err_detail = (add.stderr or add.stdout or "").strip()
            if not reinstall: error(f"WireGuard installtunnelservice failed (code {add.returncode}): {err_detail}")
            return {"suc": False, "res": add.returncode} if reinstall else {"suc": False, "res": add.returncode, "err": err_detail}
        self.connected_tunnel = "NordWireConnect"
        self.active_protocol = "wireguard"
        started = ServiceNetwork.wait_for_service(windows_service, "WireGuardTunnel$NordWireConnect", timeout=15)
        if started:
            default_nrpt = bool(conf_meta["dns"]) if reinstall else True
            ServiceNetwork.set_nrpt_dns_lock(bool(command_info.get("nrpt_dns_lock", default_nrpt)), conf_meta["dns"], flush_dns=False)
            ServiceNetwork.set_ipv6_instant_reject(bool(command_info.get("instant_reject_ipv6", True)), bool(command_info.get("split_lan", False)), command_info.get("reject_ipv6_cidrs"), flush_dns=True)
        else:
            self.active_protocol = None
            ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
            ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=False)
        return {"suc": started, "res": add.returncode} if reinstall else {"suc": started, "res": add.returncode, "protocol": "wireguard"}
    def _write_openvpn_runtime_files(self, conf_text: str, auth_text: str):
        TunnelConfig.ensure_system_only_dir(TunnelConfig.secure_tunnels_dir)
        TunnelConfig.ensure_system_only_dir(TunnelConfig.secure_runtime_dir)
        tmp_auth = TunnelConfig.secure_ovpn_auth_path + ".tmp"
        with open(tmp_auth, "w", encoding="utf-8") as auth_file: auth_file.write(auth_text)
        os.replace(tmp_auth, TunnelConfig.secure_ovpn_auth_path)
        tmp_conf = TunnelConfig.secure_ovpn_conf_path + ".tmp"
        with open(tmp_conf, "w", encoding="utf-8") as conf_file: conf_file.write(conf_text)
        os.replace(tmp_conf, TunnelConfig.secure_ovpn_conf_path)
        if os.path.isfile(TunnelConfig.secure_ovpn_status_path):
            try: os.remove(TunnelConfig.secure_ovpn_status_path)
            except Exception: pass
    def _start_openvpn_process(self, ovpn_exe: str):
        ev_name = f"NordWireConnect_OvpnExit_{os.getpid()}_{int(time.monotonic() * 1000)}"
        ev_handle = None
        try:
            if hasattr(win32event, "CreateEvent"): ev_handle = win32event.CreateEvent(None, True, False, ev_name)
        except Exception: ev_handle = None
        self.ovpn_exit_event = ev_handle
        ovpn_cmd = [ovpn_exe, "--config", TunnelConfig.secure_ovpn_conf_path] + (["--service", ev_name, "0"] if ev_handle else [])
        try:
            proc = subprocess.Popen(ovpn_cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), stdin=subprocess.DEVNULL)
        except Exception:
            self.ovpn_exit_event = None
            if ev_handle is not None:
                try: win32api.CloseHandle(ev_handle)
                except Exception: pass
            raise
        self.ovpn_proc = proc
        if getattr(proc, "pid", None):
            try:
                with open(TunnelConfig.secure_ovpn_pid_path, "w", encoding="utf-8") as pid_file: pid_file.write(str(proc.pid))
            except Exception: pass
        reader_thread = threading.Thread(target=self._read_openvpn_output, args=(proc,), daemon=True)
        reader_thread.start()
        return proc, reader_thread
    def _cmd_install_openvpn_tunnel(self, command_info: dict) -> dict:
        self.handle_command({"cmd": "unbrick-adapter"})
        self.stop_openvpn_tunnel()
        if windows_service._service_exists("WireGuardTunnel$NordWireConnect"):
            ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
            ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=False)
            windows_service.uninstall_wireguard_service("NordWireConnect")
            wg_wait = time.monotonic() + 3.0
            while time.monotonic() < wg_wait and windows_service._service_exists("WireGuardTunnel$NordWireConnect"): time.sleep(0.15)
            time.sleep(0.5)
        ovpn_exe = windows_service.openvpn_exe
        if not os.path.isfile(ovpn_exe) or System.is_reparse_point(ovpn_exe) or System.is_reparse_point(windows_service.openvpn_location): return {"suc": False, "res": "openvpn-not-installed"}
        tunnel_cfg = command_info.get("tunnel_config")
        if not isinstance(tunnel_cfg, dict): return {"suc": False, "res": "Structured tunnel_config required"}
        try: conf_text, auth_text, conf_meta = TunnelConfig.build_validated_openvpn_conf(tunnel_cfg)
        except Exception as e: return {"suc": False, "res": f"Invalid OpenVPN config: {e}"}
        self._write_openvpn_runtime_files(conf_text, auth_text)
        self.ovpn_connected = False
        self.ovpn_auth_failed = False
        self.ovpn_last_lines = []
        self.ovpn_meta = {"dns": conf_meta["dns"], "mtu": None}
        proc, reader_thread = self._start_openvpn_process(ovpn_exe)
        deadline = time.monotonic() + 20.0
        while time.monotonic() < deadline:
            if self.ovpn_connected or self.ovpn_auth_failed or proc.poll() is not None: break
            time.sleep(0.2)
        if proc.poll() is not None: reader_thread.join(timeout=0.5)
        if self.ovpn_connected and proc.poll() is None:
            if os.name == "nt" and not ServiceNetwork.openvpn_has_default_route():
                error("OpenVPN connected without default tunnel routes (0.0.0.0/1, 128.0.0.0/1); tearing down.")
                self.stop_openvpn_tunnel()
                ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
                ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=True)
                return {"suc": False, "auth_failed": False, "err": "OpenVPN tunnel routes missing", "res": 1}
            self.active_protocol = "openvpn"
            self.connected_tunnel = "NordWireConnect"
            TunnelConfig.secure_delete_file(TunnelConfig.secure_ovpn_auth_path)
            ServiceNetwork.set_nrpt_dns_lock(bool(command_info.get("nrpt_dns_lock", True)), conf_meta["dns"], flush_dns=False)
            ServiceNetwork.set_ipv6_instant_reject(bool(command_info.get("instant_reject_ipv6", True)), bool(command_info.get("split_lan", False)), command_info.get("reject_ipv6_cidrs"), flush_dns=True)
            return {"suc": True, "res": 0, "protocol": "openvpn"}
        auth_fail = self.ovpn_auth_failed
        err_tail = " | ".join(self.ovpn_last_lines[-5:])
        err_log = " | ".join(self.ovpn_last_lines[-12:])
        error(f"OpenVPN ({conf_meta['ovpn_proto']} {conf_meta['ports']}) failed to connect (auth_failed={auth_fail}): {err_log}")
        self.stop_openvpn_tunnel()
        ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
        ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=False)
        return {"suc": False, "auth_failed": auth_fail, "err": err_tail, "res": 1}
    def _cmd_combined_disconnect(self, command_info: dict) -> dict:
        self.stop_openvpn_tunnel()
        remove = windows_service.uninstall_wireguard_service("NordWireConnect")
        self.connected_tunnel = None
        self.active_protocol = None
        ServiceNetwork.set_nrpt_dns_lock(False, flush_dns=False)
        ServiceNetwork.set_ipv6_instant_reject(False, flush_dns=True)
        return {"suc": True, "res": remove.returncode if hasattr(remove, "returncode") else 0}
    def _cmd_combined_end_wireguard(self, command_info: dict) -> dict:
        self.handle_command({"cmd": "end-wireguard"})
        return self.handle_command({"cmd": "end-wireguard-installer"})
    def _cmd_tunnel_stats(self, command_info: dict) -> dict:
        stats = self._active_tunnel_stats()
        stats["seconds_since_resume"] = round(max(0.0, time.monotonic() - self.last_resume_time), 1) if self.last_resume_time > 0 else None
        return stats
    def _cmd_data_usage(self, command_info: dict) -> dict:
        stats = self._active_tunnel_stats()
        if stats.get("service_running"): return {"suc": True, "download": TunnelConfig.format_wg_bytes(stats["rx_bytes"]), "upload": TunnelConfig.format_wg_bytes(stats["tx_bytes"]), "rx_bytes": stats["rx_bytes"], "tx_bytes": stats["tx_bytes"]}
        return {"suc": False, "upload": "0 B", "download": "0 B", "rx_bytes": 0, "tx_bytes": 0}
    def _cmd_unbrick_adapter(self, command_info: dict) -> dict:
        now = time.monotonic()
        if not command_info.get("force") and (now - self.last_unbrick_time) < 60.0: return {"suc": True, "cached": True}
        ServiceNetwork.unbrick_default_adapters()
        self.last_unbrick_time = now
        return {"suc": True}
    def _cmd_wireguard_check(self, command_info: dict) -> dict:
        stats = self._active_tunnel_stats()
        return {"suc": True, "active": stats["active"], "service_running": stats["service_running"], "has_handshake": stats["has_handshake"], "handshake_age": stats["handshake_age"], "protocol": stats.get("protocol")}
    def _cmd_connection_status(self, command_info: dict) -> dict:
        if self.is_openvpn_running() and self.ovpn_connected:
            self.connected_tunnel = "NordWireConnect"
            self.active_protocol = "openvpn"
            return {"suc": True, "active": True, "tunnel": "NordWireConnect", "protocol": "openvpn"}
        if windows_service.get_service_state("WireGuardTunnel$NordWireConnect") == win32service.SERVICE_RUNNING:
            self.connected_tunnel = "NordWireConnect"
            self.active_protocol = "wireguard"
            return {"suc": True, "active": True, "tunnel": "NordWireConnect", "protocol": "wireguard"}
        self.connected_tunnel = None
        self.active_protocol = None
        return {"suc": True, "active": False, "tunnel": "NotConnected"}
    def ensure_ui_running(self):
        if time.monotonic() < self.resume_ui_after: return
        user_token = None
        env = None
        try:
            session_id = win32ts.WTSGetActiveConsoleSessionId()
            if session_id == 0xFFFFFFFF:
                self.ui_running = False
                self.last_session_id = None
                self.close_ui_handle()
                return
            if self.prevent_opening == True: return
            if self.ui_process_handle and session_id == self.last_session_id:
                if win32event.WaitForSingleObject(self.ui_process_handle, 0) == win32event.WAIT_TIMEOUT: return
                self.close_ui_handle()
            existing_pid = ServiceNetwork.find_exe_pid_in_session(nordwireconnect_location, session_id)
            if existing_pid:
                try:
                    h_existing = win32api.OpenProcess(0x00100000, False, existing_pid)
                    if h_existing:
                        self.close_ui_handle()
                        self.ui_process_handle = h_existing
                except Exception: pass
                self.ui_running = True
                self.last_session_id = session_id
                return
            explorer_exe = os.path.join(os.path.dirname(System.get_system32_dir()), "explorer.exe")
            if not ServiceNetwork.is_exe_running_in_session(explorer_exe, session_id): return
            user_token = win32ts.WTSQueryUserToken(session_id)
            env = win32profile.CreateEnvironmentBlock(user_token, False)
            startup = win32process.STARTUPINFO()
            startup.lpDesktop = "winsta0\\default"
            h_proc, h_thread, _, _ = win32process.CreateProcessAsUser(
                user_token,
                nordwireconnect_location,
                f"\"{nordwireconnect_location}\"",
                None,
                None,
                False,
                win32con.CREATE_NEW_CONSOLE | win32con.CREATE_UNICODE_ENVIRONMENT,
                env,
                app_install_dir,
                startup
            )
            try: win32api.CloseHandle(h_thread)
            except Exception: pass
            self.close_ui_handle()
            self.ui_process_handle = h_proc
            self.ui_running = True
            self.last_session_id = session_id
            info("NordWireConnect UI launched")
        except Exception as e:
            error(f"UI launch failed: {repr(e)}")
            self.ui_running = False
            self.last_session_id = None
            self.close_ui_handle()
            self.resume_ui_after = time.monotonic() + 5.0
        finally:
            if env:
                try: win32profile.DestroyEnvironmentBlock(env)
                except Exception: pass
            if user_token:
                try: win32api.CloseHandle(user_token)
                except Exception: pass

# Service Runtime
def main():
    if os.name == "nt": os.chdir(System.get_system32_dir())
    setup_logging()
    systemMessage(f"{'-'*5:^5} NordWireConnectService v{version} {'-'*5:^5}")
    cli_args = [a for a in sys.argv[1:] if a != "--service"]
    if cli_args:
        win32serviceutil.HandleCommandLine(NordWireConnectService, argv=[sys.argv[0]] + cli_args)
        return
    try:
        servicemanager.Initialize()
        servicemanager.PrepareToHostSingle(NordWireConnectService)
        mainMessage("Starting service..")
        servicemanager.StartServiceCtrlDispatcher()
    except Exception as e: error(f"Service dispatcher failed to start: {repr(e)}"); raise
if __name__ == "__main__": main()
