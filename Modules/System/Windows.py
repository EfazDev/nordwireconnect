"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import re
import csv
import sys
import time
import secrets
import itertools
import platform
import subprocess
from Modules import PyKits
from Modules.System import Security, IPC

# Variables
pip_class = PyKits.pip()
requests = PyKits.request(throw_exceptions=False)
nord_socket = IPC.SecureIPCClient()

# Runtime
def emit_message(name: str, *args, **kwargs):
    pkg = sys.modules.get(__package__)
    fn = getattr(pkg, name, None) if pkg is not None else None
    if callable(fn): return fn(*args, **kwargs)
    raise NotImplementedError
def systemMessage(message: str): return emit_message("systemMessage", message)
def mainMessage(message: str): return emit_message("mainMessage", message)
def warnMessage(message: str): return emit_message("warnMessage", message)
def successMessage(message: str): return emit_message("successMessage", message)
def errorMessage(message: str, title: str="Uh oh!"): return emit_message("errorMessage", message, title)
def successMessageBox(message: str, title: str="Success!"): return emit_message("successMessageBox", message, title)
def shell_run(cmd: list, timeout: int=30):
    pkg = sys.modules.get(__package__)
    fn = getattr(pkg, "shell_run", Security.shell_run) if pkg is not None else Security.shell_run
    return fn(cmd, timeout=timeout)

class SystemInterface:
    program_files: str
    app_data_path: str
    wireguard_location: str
    openvpn_downloads_url = Security.OPENVPN_DOWNLOADS_URL
    def __init__(self, program_files: str, app_data_path: str, wireguard_location: str):
        self.program_files = program_files
        self.app_data_path = app_data_path
        self.wireguard_location = wireguard_location
    def encrypt_data(self, key_name: str, data: str): raise NotImplementedError
    def decrypt_data(self, key_name: str, encrypted: str): raise NotImplementedError
    def setup_shortcuts(self, button: bool=False): raise NotImplementedError
    def run_sudo_cmd(self, cmd: list): raise NotImplementedError
    def run_sudo_cmd_with_code(self, cmd: list): raise NotImplementedError
    def setup_startup_service(self): raise NotImplementedError
    def service_exists(self): raise NotImplementedError
    def start_service(self): raise NotImplementedError
    def run_wireguard_command(self, command: list): raise NotImplementedError
    def install_wireguard_service(self, path: str): raise NotImplementedError
    def uninstall_wireguard_service(self, name: str): raise NotImplementedError
    def _end_wireguard(self, service): raise NotImplementedError
    def _end_wireguard_installer(self): raise NotImplementedError
    def get_current_wireguard_version(self): raise NotImplementedError
    def format_for_latest_wireguard(self, wireguard_json: dict): raise NotImplementedError
    def get_current_openvpn_version(self): raise NotImplementedError
    def format_for_latest_openvpn(self, release_html: str): raise NotImplementedError
    def install_openvpn(self, send_command=None, msi_info: dict=None): raise NotImplementedError
    def unarchive_asn_database(self, path: str): raise NotImplementedError
    def delete_shortcuts(self): raise NotImplementedError
    def delete_registry(self): raise NotImplementedError
    def relaunch_as_admin(self, allowed_flag: str=None): raise NotImplementedError
    def uninstall_app(self): raise NotImplementedError
    def reset_dns_cache(self): raise NotImplementedError
    def reset_networking(self, elevated_exec: bool=False): raise NotImplementedError
    def clear_wireguard_conf_files(self): raise NotImplementedError
    def install_wireguard(self, send_command): raise NotImplementedError
    def needing_state(self): raise NotImplementedError
    def unneeding_state(self): raise NotImplementedError
    def enable_debug_console(self, title: str="NordWireConnect", on_streams_changed=None): raise NotImplementedError
    def disable_debug_console(self, on_streams_changed=None): raise NotImplementedError
    def get_physical_gateway_mtu(self) -> int: raise NotImplementedError

class WindowsInterface(SystemInterface):
    def __init__(self):
        import win32api # type: ignore
        import win32con # type: ignore
        import win32crypt # type: ignore
        import win32event # type: ignore
        import win32process # type: ignore
        import win32service # type: ignore
        import binascii # type: ignore
        import win32com.client # type: ignore
        import win32com.shell.shell as winshell # type: ignore
        import pythoncom # type: ignore
        import ctypes # type: ignore
        import gzip # type: ignore
        pf_dir = Security.get_program_files_dir()
        appdata_dir = os.getenv("LOCALAPPDATA") or os.path.join(os.getenv("USERPROFILE") or r"C:\Windows\System32\config\systemprofile", "AppData", "Local")
        super().__init__(pf_dir, os.path.join(appdata_dir, "NordWireConnect"), os.path.join(pf_dir, "WireGuard"))
        self._win32crypt = win32crypt
        self._win32com_client = win32com.client
        self._pythoncom = pythoncom
        self._ctypes = ctypes
        self._binascii = binascii
        self._win32service = win32service
        self._win32event = win32event
        self._win32process = win32process
        self._win32api = win32api
        self._win32con = win32con
        self._winshell = winshell
        self._gzip = gzip
        self.console_allocated = False
        self.console_streams = []
        self.null_streams = []
        self.app_install_path = os.path.join(self.program_files, "NordWireConnect")
        self.wireguard_exe = os.path.join(self.program_files, "WireGuard", "wireguard.exe")
        self.wg_exe = os.path.join(self.program_files, "WireGuard", "wg.exe")
        self.openvpn_location = os.path.join(self.program_files, "OpenVPN")
        self.openvpn_exe = os.path.join(self.openvpn_location, "bin", "openvpn.exe")
        self._cached_wg_ver = (0.0, None)
        self._cached_ovpn_ver = (0.0, None)
        self._cached_gw_mtu = (0.0, None)
    def encrypt_data(self, key_name: str, data: str):
        return self._binascii.hexlify(self._win32crypt.CryptProtectData(
            data.encode("utf-16-le"), None, None, None, None, 0
        )).decode()
    def decrypt_data(self, key_name: str, encrypted: str):
        _, decrypted_password_string = self._win32crypt.CryptUnprotectData(
            self._binascii.unhexlify(encrypted), None, None, None, 0
        )
        return decrypted_password_string.decode("utf-16-le")
    def get_shortcut_folder(self, name: str) -> str:
        csidl = 0x0010 if name == "Desktop" else 0x0002
        try:
            p = self._winshell.SHGetFolderPath(0, csidl, None, 0)
            if p and os.path.isdir(p): return p
        except Exception: pass
        if name == "Desktop": return os.path.join(os.environ.get("USERPROFILE") or "", "Desktop")
        return os.path.join(os.getenv("APPDATA") or "", "Microsoft", "Windows", "Start Menu", "Programs")
    def setup_shortcuts(self, button: bool=False):
        def _create_all(target_exe: str, icon_path: str, desktop_dir: str, programs_dir: str):
            shell = self._win32com_client.Dispatch("WScript.Shell")
            desk_short = shell.CreateShortcut(os.path.join(desktop_dir, "NordWireConnect.lnk"))
            desk_short.TargetPath = target_exe
            desk_short.IconLocation = icon_path
            desk_short.Description = "Open NordWireConnect for VPN!"
            desk_short.Save()
            startm_short = shell.CreateShortcut(os.path.join(programs_dir, "NordWireConnect.lnk"))
            startm_short.TargetPath = target_exe
            startm_short.IconLocation = icon_path
            startm_short.Description = "Open NordWireConnect for VPN!"
            startm_short.Save()
        try:
            installed_exe = os.path.join(self.app_install_path, "NordWireConnect.exe")
            target_exe = installed_exe if os.path.exists(installed_exe) else os.path.abspath(sys.argv[0] or sys.executable)
            icon_path = os.path.join(self.app_install_path, "Resources", "app_icon.ico")
            desktop_dir = self.get_shortcut_folder("Desktop")
            programs_dir = self.get_shortcut_folder("Programs")
            self._pythoncom.CoInitialize()
            try: _create_all(target_exe, icon_path, desktop_dir, programs_dir)
            finally: self._pythoncom.CoUninitialize()
            if button == True: successMessageBox("Successfully set up shortcuts for NordWireConnect!", "NordWireConnect")
        except Exception as e: errorMessage(f"Unable to save shortcuts: {str(e)}")
    def run_sudo_cmd(self, cmd: list):
        target_dir = os.path.dirname(os.path.abspath(cmd[0])) if cmd and os.path.exists(cmd[0]) else None
        return self._ctypes.windll.shell32.ShellExecuteW(
            None,
            "runas",
            cmd[0],
            subprocess.list2cmdline(cmd[1:]),
            target_dir,
            1
        )
    def run_sudo_cmd_with_code(self, cmd: list):
        proc = self._winshell.ShellExecuteEx(
            lpVerb="runas",
            lpFile=cmd[0],
            lpParameters=subprocess.list2cmdline(cmd[1:]),
            nShow=self._win32con.SW_SHOWNORMAL,
            fMask=0x00000040
        )
        handle = proc["hProcess"]
        try:
            self._win32event.WaitForSingleObject(handle, self._win32event.INFINITE)
            exit_code = self._win32process.GetExitCodeProcess(handle)
            return exit_code
        finally:
            try: self._win32api.CloseHandle(handle)
            except Exception: pass
    def setup_startup_service(self):
        name = "NordWireConnectService"
        service_exe = os.path.join(self.app_install_path, "NordWireConnect.exe")
        if not os.path.isfile(service_exe): raise FileNotFoundError(service_exe)
        scm = self._win32service.OpenSCManager(None, None, self._win32service.SC_MANAGER_ALL_ACCESS)
        try:
            try:
                old_svc = self._win32service.OpenService(scm, name, self._win32service.SERVICE_ALL_ACCESS)
                try:
                    try: self._win32service.ControlService(old_svc, self._win32service.SERVICE_CONTROL_STOP)
                    except Exception: pass
                    try: self._win32service.DeleteService(old_svc)
                    except Exception: pass
                finally: self._win32service.CloseServiceHandle(old_svc)
                self.wait_for_service_deleted(name, timeout=10.0)
            except Exception: pass
            svc = self._win32service.CreateService(
                scm,
                name,
                name,
                self._win32service.SERVICE_ALL_ACCESS,
                self._win32service.SERVICE_WIN32_OWN_PROCESS,
                self._win32service.SERVICE_AUTO_START,
                self._win32service.SERVICE_ERROR_NORMAL,
                f'"{service_exe}" --service',
                None,
                0,
                None,
                None,
                None
            )
            try: self._win32service.StartService(svc, None)
            finally: self._win32service.CloseServiceHandle(svc)
        finally: self._win32service.CloseServiceHandle(scm)
    def service_exists(self): return self.get_service_state("NordWireConnectService") == self._win32service.SERVICE_RUNNING and nord_socket.exists()
    def start_service(self):
        stale_bat = os.path.join(self.app_data_path, "StartService.bat")
        if os.path.exists(stale_bat):
            try: os.remove(stale_bat)
            except Exception: pass
        self.relaunch_as_admin("-start-nord-wire-connect-service")
    def run_wireguard_command(self, command: list, timeout: int=10): return subprocess.run([self.wg_exe] + command, capture_output=True, text=True, timeout=timeout, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
    def get_service_state(self, service_name: str):
        scm = None
        svc = None
        try:
            scm = self._win32service.OpenSCManager(None, None, self._win32service.SC_MANAGER_CONNECT)
            svc = self._win32service.OpenService(scm, service_name, self._win32service.SERVICE_QUERY_STATUS)
            return self._win32service.QueryServiceStatus(svc)[1]
        except Exception: return None
        finally:
            if svc:
                try: self._win32service.CloseServiceHandle(svc)
                except Exception: pass
            if scm:
                try: self._win32service.CloseServiceHandle(scm)
                except Exception: pass
    def _service_exists(self, service_name: str) -> bool: return self.get_service_state(service_name) is not None
    def wait_for_service_deleted(self, service_name: str, timeout: float=12.0) -> bool:
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            if not self._service_exists(service_name): return True
            time.sleep(0.1)
        return not self._service_exists(service_name)
    def install_wireguard_service(self, path: str):
        tunnel_name = os.path.splitext(os.path.basename(path))[0]
        if self._service_exists("WireGuardTunnel$" + tunnel_name): self.uninstall_wireguard_service(tunnel_name)
        return subprocess.run([self.wireguard_exe, "/installtunnelservice", path], capture_output=True, text=True, timeout=25, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
    def reinstall_wireguard_service(self, name: str, path: str): return subprocess.run([self.wg_exe, "syncconf", name, path], capture_output=True, text=True, timeout=15, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
    def uninstall_wireguard_service(self, name: str="NordWireConnect"):
        t_name = "NordWireConnect"
        svc_name = "WireGuardTunnel$" + t_name
        if not self._service_exists(svc_name): return subprocess.CompletedProcess(args=[self.wireguard_exe, "/uninstalltunnelservice", t_name], returncode=0, stdout="", stderr="")
        res = subprocess.run([self.wireguard_exe, "/uninstalltunnelservice", t_name], capture_output=True, text=True, timeout=20, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        if res.returncode != 0 and self._service_exists(svc_name):
            subprocess.run([Security.sys_exe("sc.exe"), "stop", svc_name], capture_output=True, timeout=10, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
            subprocess.run([Security.sys_exe("sc.exe"), "delete", svc_name], capture_output=True, timeout=10, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        self.wait_for_service_deleted(svc_name, timeout=12.0)
        return res
    def _end_wireguard(self, service):
        service.handle_command({"cmd": "uninstall-wire-tunnel"})
        service.connected_tunnel = None
        return {"suc": True, "res": 0}
    def _end_wireguard_installer(self):
        end = shell_run([Security.sys_exe("taskkill.exe"), "/IM", "wireguard-installer.exe", "/F"])
        return {"suc": end.returncode == 0, "res": end.returncode}
    def get_current_wireguard_version(self, force: bool=False):
        if not os.path.isfile(self.wireguard_exe):
            self._cached_wg_ver = (0.0, None)
            return None
        now = time.monotonic()
        if not force and self._cached_wg_ver[1] and (now - self._cached_wg_ver[0]) < 60.0: return self._cached_wg_ver[1]
        for p in [
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
            r"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
        ]:
            root_key = None
            try:
                root_key = self._win32api.RegOpenKey(self._win32con.HKEY_LOCAL_MACHINE, p)
                count = self._win32api.RegQueryInfoKey(root_key)[0]
                for i in range(count):
                    subkey = None
                    try:
                        subkey_name = self._win32api.RegEnumKey(root_key, i)
                        subkey = self._win32api.RegOpenKey(root_key, subkey_name)
                        name = self._win32api.RegQueryValueEx(subkey, "DisplayName")[0]
                        if "WireGuard" in name:
                            ver = self._win32api.RegQueryValueEx(subkey, "DisplayVersion")[0]
                            self._cached_wg_ver = (now, ver)
                            return ver
                    except Exception: continue
                    finally:
                        if subkey:
                            try: self._win32api.RegCloseKey(subkey)
                            except Exception: pass
            except Exception: continue
            finally:
                if root_key:
                    try: self._win32api.RegCloseKey(root_key)
                    except Exception: pass
        self._cached_wg_ver = (0.0, None)
        return None
    def format_for_latest_wireguard(self, wireguard_json: dict):
        if not isinstance(wireguard_json, dict): return None
        v = wireguard_json.get("windowsdl-win")
        if isinstance(v, dict) and v.get("uptodate") and v.get("version"): return v
    def get_current_openvpn_version(self, force: bool=False):
        if not os.path.isfile(self.openvpn_exe) or Security.is_reparse_point(self.openvpn_exe) or Security.is_reparse_point(self.openvpn_location):
            self._cached_ovpn_ver = (0.0, None)
            return None
        now = time.monotonic()
        if not force and self._cached_ovpn_ver[1] and (now - self._cached_ovpn_ver[0]) < 60.0: return self._cached_ovpn_ver[1]
        for p in [
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
            r"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
        ]:
            root_key = None
            try:
                root_key = self._win32api.RegOpenKey(self._win32con.HKEY_LOCAL_MACHINE, p)
                count = self._win32api.RegQueryInfoKey(root_key)[0]
                for i in range(count):
                    subkey = None
                    try:
                        subkey_name = self._win32api.RegEnumKey(root_key, i)
                        subkey = self._win32api.RegOpenKey(root_key, subkey_name)
                        name = str(self._win32api.RegQueryValueEx(subkey, "DisplayName")[0] or "")
                        if "openvpn" in name.lower() and "connect" not in name.lower():
                            ver = str(self._win32api.RegQueryValueEx(subkey, "DisplayVersion")[0] or "").strip()
                            if ver:
                                m_v = re.search(r"([0-9]+(?:\.[0-9]+)+)", ver)
                                out_v = m_v.group(1) if m_v else ver
                                self._cached_ovpn_ver = (now, out_v)
                                return out_v
                    except Exception: continue
                    finally:
                        if subkey:
                            try: self._win32api.RegCloseKey(subkey)
                            except Exception: pass
            except Exception: continue
            finally:
                if root_key:
                    try: self._win32api.RegCloseKey(root_key)
                    except Exception: pass
        try:
            res = subprocess.run([self.openvpn_exe, "--version"], capture_output=True, text=True, timeout=5, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
            m = re.search(r"OpenVPN\s+([0-9]+(?:\.[0-9]+)+)", (res.stdout or "") + "\n" + (res.stderr or ""))
            if m:
                self._cached_ovpn_ver = (now, m.group(1))
                return m.group(1)
        except Exception: pass
        self._cached_ovpn_ver = (0.0, None)
        return None
    def format_for_latest_openvpn(self, release_html: str):
        if not isinstance(release_html, str) or not release_html: return None
        arch = "arm64" if platform.machine().lower() in ("arm64", "aarch64") else "amd64"
        best = None
        for m in re.finditer(rf'(?:href=["\'](?:[^"\']*/)?|https://swupdate\.openvpn\.(?:org|net)/community/releases/)(OpenVPN-(2\.\d+\.\d+)-I(\d+)-{arch}\.msi)(?:["\']|(?=[\s<>\)]|$))', release_html, re.IGNORECASE):
            fname, ver, bld = m.group(1), m.group(2), int(m.group(3))
            if not re.match(r"^OpenVPN-2\.\d+\.\d+-I\d+-(?:amd64|arm64)\.msi$", fname): continue
            key = (tuple(int(x) for x in ver.split(".")), bld)
            if best is None or key > best[0]: best = (key, ver, fname)
        if not best: return None
        _, ver, fname = best
        return {"version": ver, "filename": fname, "url": f"https://swupdate.openvpn.org/community/releases/{fname}"}
    def install_openvpn(self, send_command=None, msi_info: dict=None):
        info = msi_info
        if not isinstance(info, dict) or not info.get("url"):
            try:
                resp = requests.get(Security.OPENVPN_DOWNLOADS_URL, timeout=15)
                if resp.ok: info = self.format_for_latest_openvpn(resp.text)
            except Exception: info = None
        download_url = str(info.get("url") or "") if isinstance(info, dict) else ""
        if not (download_url.startswith("https://swupdate.openvpn.org/community/releases/OpenVPN-") or download_url.startswith("https://swupdate.openvpn.net/community/releases/OpenVPN-")):
            errorMessage("Unable to locate latest OpenVPN installer URL.")
            return False
        installer_path = os.path.join(self.app_data_path, f"openvpn_installer_{secrets.token_hex(6)}.msi")
        mainMessage("Downloading OpenVPN installer...")
        download = requests.download(download_url, installer_path)
        if download.ok and str(getattr(download, "url", "") or "").lower().startswith("https://"):
            lock_h = Security.lock_file_read_only(installer_path)
            try:
                if os.name == "nt" and lock_h is None:
                    errorMessage("Unable to lock downloaded OpenVPN installer before verification.")
                    return False
                sig_ok, sig_msg = Security.verify_authenticode_signature(installer_path, expected_signers=("openvpn inc.", "openvpn, inc.", "openvpn inc", "openvpn technologies", "openvpn technologies, inc."), file_handle=lock_h)
                if not sig_ok:
                    errorMessage(f"OpenVPN installer signature check failed: {sig_msg}")
                    return False
                mainMessage("Installing OpenVPN...")
                try: ovpn_exit_code = self.run_sudo_cmd_with_code([Security.sys_exe("msiexec.exe"), "/i", installer_path, "/passive", "/norestart"])
                except Exception as e:
                    errorMessage(f"OpenVPN installer could not be launched: {e}")
                    return False
                if ovpn_exit_code in (0, 3010):
                    self._cached_ovpn_ver = (0.0, None)
                    mainMessage("OpenVPN installed successfully.")
                    time.sleep(2)
                    return True
                errorMessage(f"OpenVPN installer exited with code {ovpn_exit_code}.")
                return False
            finally:
                Security.unlock_file_handle(lock_h)
                if os.path.exists(installer_path):
                    try: os.remove(installer_path)
                    except Exception: pass
        else:
            errorMessage(f"Unable to download OpenVPN installer (HTTP {getattr(download, 'status_code', 'error')}).")
            if os.path.exists(installer_path):
                try: os.remove(installer_path)
                except Exception: pass
            return False
    def unarchive_asn_database(self, path: str, max_rows: int=2000000, max_line_len: int=1024):
        results = []
        with open(path, "rb") as bf: is_gz = bf.read(2) == b"\x1f\x8b"
        opener = self._gzip.open(path, "rt", encoding="utf-8", errors="replace", newline="") if is_gz else open(path, "r", encoding="utf-8", errors="replace", newline="")
        with opener as f:
            first_line = ""
            for raw in f:
                if len(raw) > max_line_len: continue
                s = raw.strip()
                if s and not s.startswith("#"): first_line = raw; break
            if not first_line: return results
            chained = (ln for ln in itertools.chain([first_line], f) if len(ln) <= max_line_len)
            if "\t" in first_line:
                for raw_line in chained:
                    line = raw_line.rstrip("\r\n")
                    if not line or line.startswith("#"): continue
                    parts = line.split("\t")
                    if len(parts) < 3: continue
                    start_ip, end_ip, asn = parts[0].strip(), parts[1].strip(), parts[2].strip()
                    asn_name = parts[4].strip() if len(parts) >= 5 else ""
                    if not asn.isdigit() or asn == "0" or "." not in start_ip or "." not in end_ip: continue
                    if not asn_name or asn_name.lower() in ("none", "unknown", "not routed"): asn_name = f"AS{asn}"
                    if len(results) >= max_rows: raise ValueError("ASN database exceeds row limit")
                    results.append({"s_ip": start_ip, "e_ip": end_ip, "asn": asn, "asn_name": asn_name})
            else:
                for row in csv.reader(chained):
                    if len(row) < 3: continue
                    start_ip, end_ip, asn = row[0].strip(), row[1].strip(), row[2].strip()
                    if start_ip.startswith("#"): continue
                    asn_name = row[3].strip() if len(row) >= 4 else ""
                    if not asn.isdigit() or asn == "0" or "." not in start_ip or "." not in end_ip: continue
                    if not asn_name or asn_name.lower() in ("none", "unknown", "not routed"): asn_name = f"AS{asn}"
                    if len(results) >= max_rows: raise ValueError("ASN database exceeds row limit")
                    results.append({"s_ip": start_ip, "e_ip": end_ip, "asn": asn, "asn_name": asn_name})
        return results
    def delete_shortcuts(self):
        try:
            for folder in ("Desktop", "Programs"):
                p = os.path.join(self.get_shortcut_folder(folder), "NordWireConnect.lnk")
                if os.path.exists(p) and not os.path.islink(p): os.remove(p)
        except Exception as e: errorMessage(f"Unable to delete shortcuts: {str(e)}")
    def delete_registry(self):
        for reg_path in (IPC.IPC_REG_PATH, "Software\\NordWireConnect", r"Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect"):
            try: self._win32api.RegDeleteKey(self._win32con.HKEY_LOCAL_MACHINE, reg_path)
            except Exception as e:
                if getattr(e, "winerror", None) != 2 and getattr(e, "args", [None])[0] != 2: errorMessage(f"Unable to delete registry: {str(e)}")
    def relaunch_as_admin(self, allowed_flag: str=None):
        if allowed_flag is not None and allowed_flag not in Security.ALLOWED_ELEVATED_FLAGS: raise ValueError(f"Disallowed elevated flag: {allowed_flag}")
        is_compiled = bool(getattr(sys, "frozen", False) or "__compiled__" in globals())
        installed_exe = os.path.join(self.app_install_path, "NordWireConnect.exe")
        if is_compiled:
            exe = installed_exe if os.path.exists(installed_exe) else os.path.abspath(sys.argv[0])
            cmd = [exe] + ([allowed_flag] if allowed_flag else [])
        else:
            cmd = [sys.executable, os.path.abspath(sys.argv[0])] + ([allowed_flag] if allowed_flag else [])
        self.run_sudo_cmd(cmd)
        if allowed_flag == "-uninstall-nord-wire-connect": sys.exit(0)
    def uninstall_app(self):
        if not pip_class.getIfRunningWindowsAdmin():
            mainMessage("Please relaunch this program as Admin to uninstall!")
            self.relaunch_as_admin("-uninstall-nord-wire-connect")
            return
        os.chdir(Security.get_system32_dir())
        mainMessage("Stopping active WireGuard / OpenVPN tunnels..")
        try: self.uninstall_wireguard_service("NordWireConnect")
        except Exception: pass
        for c in (
            [Security.sys_exe("taskkill.exe"), "/IM", "openvpn.exe", "/F"],
            [Security.sys_exe("netsh.exe"), "advfirewall", "firewall", "delete", "rule", "name=NordWireConnect_InstantRejectIPv6"],
            [Security.sys_exe("reg.exe"), "delete", r"HKLM\SYSTEM\CurrentControlSet\Services\Dnscache\Parameters\DnsPolicyConfig\NordWireConnect", "/f"],
            [Security.sys_exe("netsh.exe"), "interface", "ipv6", "set", "prefixpolicy", "::ffff:0:0/96", "35", "4"],
        ):
            try: subprocess.run(c, capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
            except Exception: pass
        mainMessage("Uninstalling Service..")
        subprocess.run([Security.sys_exe("sc.exe"), "stop", "NordWireConnectService"], capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        subprocess.run([Security.sys_exe("sc.exe"), "delete", "NordWireConnectService"], capture_output=True, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        subprocess.run([Security.sys_exe("taskkill.exe"), "/IM", "NordWireConnectService.exe", "/F"], capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        self.wait_for_service_deleted("NordWireConnectService", timeout=10.0)
        if os.path.exists(os.path.join(self.app_install_path, "Service", "NordWireConnectService.exe")):
            try: os.remove(os.path.join(self.app_install_path, "Service", "NordWireConnectService.exe"))
            except Exception: pass
        mainMessage("Clearing shortcuts on current user..")
        self.delete_shortcuts()
        mainMessage("Clearing Registry..")
        self.delete_registry()
        mainMessage("Removing app..")
        target_dir = os.path.abspath(os.path.normpath(self.app_install_path))
        expected_dir = os.path.abspath(os.path.normpath(os.path.join(Security.get_program_files_dir(), "NordWireConnect")))
        if os.path.normcase(target_dir) != os.path.normcase(expected_dir) or any(c in target_dir for c in '&|<>^%"!\r\n'):
            errorMessage(f"Refusing to remove unexpected install path: {target_dir}")
            return
        cmd = f"\"{Security.sys_exe('timeout.exe')}\" /t 2 >nul & \"{Security.sys_exe('taskkill.exe')}\" /IM NordWireConnect.exe /F >nul 2>&1 & rmdir /s /q \"{target_dir}\""
        subprocess.Popen([Security.sys_exe("cmd.exe"), "/d", "/c", cmd], creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        sys.exit(0)
    def reset_dns_cache(self):
        try: subprocess.run([Security.sys_exe("ipconfig.exe"), "/flushdns"], check=True, capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        except Exception as e: errorMessage(f"Unable to reset DNS Cache: {str(e)}")
    def reset_networking(self, elevated_exec: bool=False):
        stale_bat = os.path.join(self.app_data_path, "ResetNetwork.bat")
        if os.path.exists(stale_bat) and not os.path.islink(stale_bat):
            try: os.remove(stale_bat)
            except Exception: pass
        if not elevated_exec and not pip_class.getIfRunningWindowsAdmin():
            self.relaunch_as_admin("-reset-nord-wire-connect-networking")
            return
        if os.name == "nt": os.chdir(Security.get_system32_dir())
        try:
            cmds = [
                [Security.sys_exe("reg.exe"), "delete", r"HKLM\SYSTEM\CurrentControlSet\Services\Dnscache\Parameters\DnsPolicyConfig\NordWireConnect", "/f"],
                [Security.sys_exe("netsh.exe"), "advfirewall", "firewall", "delete", "rule", "name=NordWireConnect_InstantRejectIPv6"],
                [Security.sys_exe("netsh.exe"), "interface", "ipv6", "set", "prefixpolicy", "::ffff:0:0/96", "35", "4"],
                [Security.sys_exe("netsh.exe"), "winsock", "reset"],
                [Security.sys_exe("netsh.exe"), "int", "ip", "reset"],
                [Security.sys_exe("ipconfig.exe"), "/release"],
                [Security.sys_exe("ipconfig.exe"), "/renew"],
                [Security.sys_exe("ipconfig.exe"), "/flushdns"],
                [Security.sys_exe("shutdown.exe"), "/f", "/r", "/t", "3"],
            ]
            for c in cmds: subprocess.run(c, capture_output=True, check=False, creationflags=subprocess.CREATE_NO_WINDOW, stdin=subprocess.DEVNULL)
        except Exception as e: errorMessage(f"Unable to reset Networking: {str(e)}")
    def clear_wireguard_conf_files(self):
        try:
            mainMessage("Clearing Wireguard .conf files..")
            for filename in os.listdir(self.app_data_path):
                if filename.endswith(".conf"): os.remove(os.path.join(self.app_data_path, filename))
        except Exception as e: errorMessage(f"Unable to clear Wireguard .conf files: {str(e)}")
    def install_wireguard(self, send_command):
        download_url = "https://download.wireguard.com/windows-client/wireguard-installer.exe"
        installer_path = os.path.join(self.app_data_path, f"wireguard_installer_{secrets.token_hex(6)}.exe")
        mainMessage("Downloading WireGuard installer...")
        download = requests.download(download_url, installer_path)
        if download.ok and str(getattr(download, "url", "") or "").lower().startswith("https://"):
            lock_h = Security.lock_file_read_only(installer_path)
            try:
                if os.name == "nt" and lock_h is None:
                    errorMessage("Unable to lock downloaded WireGuard installer before verification.")
                    return False
                sig_ok, sig_msg = Security.verify_authenticode_signature(installer_path, expected_signers=("wireguard llc",), file_handle=lock_h)
                if not sig_ok:
                    errorMessage(f"WireGuard installer signature check failed: {sig_msg}")
                    return False
                mainMessage("Installing WireGuard...")
                wireguard_exit_code = self.run_sudo_cmd_with_code([installer_path])
                send_command("combined-end-wireguard")
                time.sleep(1)
                if wireguard_exit_code == 0:
                    self._cached_wg_ver = (0.0, None)
                    mainMessage("WireGuard installed successfully.")
                    time.sleep(3)
                    return True
                return False
            finally:
                Security.unlock_file_handle(lock_h)
                if os.path.exists(installer_path):
                    try: os.remove(installer_path)
                    except Exception: pass
        else: return False
    def needing_state(self): self._ctypes.windll.kernel32.SetThreadExecutionState(0x80000001 | 0x00000040)
    def unneeding_state(self): self._ctypes.windll.kernel32.SetThreadExecutionState(0x80000000)
    def _enable_ansi_on_console(self):
        kernel32 = self._ctypes.windll.kernel32
        ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
        for handle_id in (-11, -12):
            handle = kernel32.GetStdHandle(handle_id)
            if not handle or handle == -1: continue
            mode = self._ctypes.c_uint32()
            if not kernel32.GetConsoleMode(handle, self._ctypes.byref(mode)): continue
            kernel32.SetConsoleMode(handle, mode.value | ENABLE_VIRTUAL_TERMINAL_PROCESSING)
    def _disable_console_close_button(self):
        hwnd = self._ctypes.windll.kernel32.GetConsoleWindow()
        if not hwnd: return
        hmenu = self._ctypes.windll.user32.GetSystemMenu(hwnd, False)
        if not hmenu: return
        self._ctypes.windll.user32.DeleteMenu(hmenu, 0xF060, 0x0000)
    def enable_debug_console(self, title: str="NordWireConnect", on_streams_changed=None) -> bool:
        kernel32 = self._ctypes.windll.kernel32
        allocated = False
        if kernel32.GetConsoleWindow() == 0:
            if not kernel32.AllocConsole(): return False
            self.console_allocated = True
            allocated = True
        kernel32.SetConsoleTitleW(title)
        self._disable_console_close_button()
        self._enable_ansi_on_console()
        old_nulls = self.null_streams
        self.null_streams = []
        out_f = open("CONOUT$", "w", encoding="utf-8", buffering=1)
        err_f = open("CONOUT$", "w", encoding="utf-8", buffering=1)
        in_f = open("CONIN$", "r", encoding="utf-8")
        self.console_streams = [out_f, err_f, in_f]
        sys.stdout, sys.stderr, sys.stdin = out_f, err_f, in_f
        sys.__stdout__, sys.__stderr__, sys.__stdin__ = out_f, err_f, in_f
        if on_streams_changed: on_streams_changed()
        for s in old_nulls:
            try: s.close()
            except Exception: pass
        return allocated
    def disable_debug_console(self, on_streams_changed=None) -> bool:
        if not self.console_allocated: return False
        old_streams = self.console_streams
        self.console_streams = []
        null_out = open(os.devnull, "w", encoding="utf-8")
        null_err = open(os.devnull, "w", encoding="utf-8")
        null_in = open(os.devnull, "r", encoding="utf-8")
        self.null_streams = [null_out, null_err, null_in]
        sys.stdout, sys.stderr, sys.stdin = null_out, null_err, null_in
        if on_streams_changed: on_streams_changed()
        for s in old_streams:
            try: s.close()
            except Exception: pass
        self._ctypes.windll.kernel32.FreeConsole()
        self.console_allocated = False
        return True
    def get_physical_gateway_mtu(self, force: bool=False) -> int:
        now = time.monotonic()
        if not force and self._cached_gw_mtu[1] is not None and (now - self._cached_gw_mtu[0]) < 30.0: return self._cached_gw_mtu[1]
        mtu_res = 1500
        try:
            route_out = shell_run(["netsh", "interface", "ipv4", "show", "route"], timeout=4).stdout
            for line in route_out.splitlines():
                lower_line = line.lower()
                if "nordwireconnect" in lower_line or "wireguard" in lower_line or "0.0.0.0/0" not in line: continue
                parts = line.split()
                for i, tok in enumerate(parts):
                    if tok == "0.0.0.0/0" and i + 1 < len(parts) and parts[i + 1].isdigit():
                        iface_out = shell_run(["netsh", "interface", "ipv4", "show", "interface", parts[i + 1]], timeout=4).stdout
                        m = re.search(r"\bmtu\s*:\s*(\d+)", iface_out, re.IGNORECASE)
                        if m:
                            mtu_val = int(m.group(1))
                            if 576 <= mtu_val <= 9000: mtu_res = mtu_val
                        break
        except Exception: pass
        self._cached_gw_mtu = (now, mtu_res)
        return mtu_res

supported_systems = ["Windows"]
not_supported_txt = "NordWireConnect is only supported on Windows and macOS."
if platform.system() == "Windows": system = WindowsInterface()
