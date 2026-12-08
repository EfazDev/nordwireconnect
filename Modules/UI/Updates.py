"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import hashlib
import secrets
from Modules import System
from Modules.Network import Connection
from Modules.Core import State, Account
messagebox = State.messagebox

# Runtime
def setup():
    State.pystray_icon.visible = True
    with State.icon_lock:
        State.tray_ready.set()
        if State.current_icon_name != "app_icon.ico":
            State.pystray_icon.icon = os.path.join(State.program_files, "Resources", State.current_icon_name)
            State.update_tray()
def quit_app():
    State.pause_until_monotonic = 0.0
    State.paused_target = None
    try:
        if State.add_data_count > 0:
            State.add_data_count = 0
            State.save_configuration(quiet=True)
        if State.config_data.get("auto_connect", True):
            State.session_data["connected"] = False
            Connection.disconnect(only_disconnect=True)
        else:
            Connection.disconnect()
            session_path = os.path.join(State.app_data_path, "NordSessionData.json")
            if os.path.exists(session_path): os.remove(session_path)
    except Exception: pass
    if State.pystray_icon: State.pystray_icon.stop()
    State.stop_app = True
def about():
    def a(): messagebox.showinfo("About NordWireConnect", f"Version: v{State.version}\nMade by @EfazDev\nhttps://www.efaz.dev")
    if State.tk_root: State.ui_queue.put(a)
    else: State.addToThread(a, ())
def relaunch_as_admin(): State.system_class.relaunch_as_admin()
def setup_shortcuts(button: bool=False): return State.system_class.setup_shortcuts(button=button)
def delete_shortcuts(): State.system_class.delete_shortcuts()
def delete_registry(): State.system_class.delete_registry()
def uninstall_app(): State.system_class.uninstall_app()
def check_stop_flag():
    if State.stop_app:
        State.mainMessage("Exiting app..")
        State.send_command("ui-closing")
        if State.one_instance_lock and State.one_instance_lock.exists(): State.one_instance_lock.release()
        State.tk_root.quit()
        sys.exit(0)
        return
    State.tk_root.after(100, check_stop_flag)
def worker():
    while True:
        func, args = State.work_queue.get()
        try: func(*args)
        except Exception as e: State.errorMessage(f"Error while running worker ({getattr(func, '__name__', repr(func))}): {State.trace(e)}")
        finally: State.work_queue.task_done()
def drain_ui_queue():
    if State.stop_app: check_stop_flag(); return
    while not State.ui_queue.empty():
        try:
            func = State.ui_queue.get_nowait()
            if func: func()
        except Exception as e: State.errorMessage(f"Error handling UI event: {State.trace(e)}")
    if State.stop_app: check_stop_flag()
def poll_ui_queue():
    drain_ui_queue()
    if not State.stop_app: State.tk_root.after(1000, poll_ui_queue)
def tkinter_install_wireguard_updates(latest_ver: str):
    try:
        if not isinstance(latest_ver, dict) or not latest_ver.get("version"): return
        if messagebox.askyesno("Wireguard Update Available!", f"Wireguard v{latest_ver['version']} is now available to be downloaded!\nDo you wish to proceed?", icon="info"):
            def run_wireguard():
                try:
                    response = State.system_class.install_wireguard(State.send_command)
                    if not response:
                        State.errorMessage("Failed to download WireGuard installer.")
                        status_info = State.send_command("connection-status", timeout=3)
                        if not (State.session_data.get("connected") == True and isinstance(status_info, dict) and status_info.get("active") == True):
                            State.mark_not_connected()
                            State.set_icon("error.ico")
                except Exception as e: State.errorMessage(f"Unable to check for new updates due to an exception: {State.trace(e)}")
            State.addToThread(run_wireguard, ())
    except Exception as e: State.errorMessage(f"Unable to check for new updates due to an exception: {State.trace(e)}")
def verify_and_run_installer(installer_path: str, expected_sha256: str=None):
    lock_handle = System.lock_file_read_only(installer_path)
    launched = False
    try:
        if os.name == "nt" and lock_handle is None:
            State.errorMessage("Unable to lock downloaded update installer before verification.")
            return
        if isinstance(expected_sha256, str) and expected_sha256.strip():
            file_hash = hashlib.sha256()
            with open(installer_path, "rb") as update_file:
                for chunk in iter(lambda: update_file.read(65536), b""): file_hash.update(chunk)
            if file_hash.hexdigest().lower() != expected_sha256.strip().lower():
                State.errorMessage("Update download failed SHA-256 verification and was blocked.")
                return
        allowed_signers = list(State.expected_update_signers)
        expected_thumbprints = None
        if bool(getattr(sys, "frozen", False) or "__compiled__" in globals()):
            current_cn, current_fp = System.get_authenticode_leaf_info(os.path.abspath(sys.argv[0]))
            if current_cn and current_cn not in allowed_signers: allowed_signers.append(current_cn)
            if current_fp: expected_thumbprints = (current_fp,)
        sig_ok, sig_msg = System.verify_authenticode_signature(installer_path, expected_signers=tuple(allowed_signers), expected_thumbprints=expected_thumbprints, file_handle=lock_handle)
        if not sig_ok:
            State.errorMessage(f"Update installer failed digital signature verification ({sig_msg}) and was blocked.")
            return
        if State.config_data.get("auto_connect", True):
            State.session_data["connected"] = False
            Connection.disconnect(only_disconnect=True)
        else:
            Connection.disconnect()
            session_path = os.path.join(State.app_data_path, "NordSessionData.json")
            if os.path.exists(session_path): os.remove(session_path)
        shell_result = State.system_class.run_sudo_cmd([installer_path])
        if shell_result > 32:
            launched = True
            State.send_command("ui-closing", timeout=5)
            if State.pystray_icon: State.pystray_icon.stop()
            State.stop_app = True
        else: State.warnMessage(f"Installer launch was canceled or failed (ShellExecuteW={shell_result}).")
    finally:
        System.unlock_file_handle(lock_handle)
        if not launched and os.path.exists(installer_path):
            try: os.remove(installer_path)
            except Exception: pass
def tkinter_install_updates(latest_ver: str, expected_sha256: str=None):
    try:
        if not isinstance(latest_ver, str) or not State.safe_version_re.match(latest_ver):
            State.errorMessage("Invalid update version string received.")
            return
        State.mainMessage(f"Update v{latest_ver} is now available!")
        if not messagebox.askyesno("Update Available!", f"NordWireConnect v{latest_ver} is now available to be downloaded from GitHub!\nDo you wish to proceed?", icon="info"): return
        def run_update():
            try:
                installer_path = os.path.join(State.app_data_path, f"NordWireConnectInstaller_{secrets.token_hex(6)}.exe")
                download_progress = State.requests.download(f"https://github.com/EfazDev/nordwireconnect/releases/download/v{latest_ver}/NordWireConnectInstaller.exe", installer_path)
                if download_progress.ok and str(getattr(download_progress, "url", "") or "").lower().startswith("https://"):
                    verify_and_run_installer(installer_path, expected_sha256=expected_sha256)
                else:
                    if os.path.exists(installer_path): os.remove(installer_path)
                    State.errorMessage("Unable to download NordWireConnectInstaller from GitHub!")
            except Exception as e: State.errorMessage(f"Unable to check for new updates due to an exception: {State.trace(e)}")
        State.addToThread(run_update, ())
    except Exception as e: State.errorMessage(f"Unable to check for new updates due to an exception: {State.trace(e)}")
def check_for_updates():
    try:
        latest_version = Account.get_latest_version()
        if not latest_version:
            State.errorMessage("Unable to check for new updates! Check your internet connection..")
            return
        if State.is_newer_version(latest_version["version"], State.version):
            latest_ver = str(latest_version["version"])
            if not State.safe_version_re.match(latest_ver):
                State.errorMessage("Invalid update version string returned by update server.")
                return
            test_available = State.requests.head(f"https://github.com/EfazDev/nordwireconnect/releases/download/v{latest_ver}/NordWireConnectInstaller.exe")
            if not test_available.ok:
                State.errorMessage("I'm sorry! The latest version is currently unavailable to be downloaded. Please check back later!")
                return
            State.tk_root.after(100, tkinter_install_updates, latest_ver, latest_version.get("sha256"))
        else: State.errorMessage("You're already on the latest version of NordWireConnect!")
    except Exception as e: State.errorMessage(f"Unable to check for new updates due to an exception: {State.trace(e)}")
def tkinter_install_openvpn_updates(latest_ver: dict, is_fresh: bool=False):
    try:
        if not isinstance(latest_ver, dict) or not latest_ver.get("version"): return
        prompt_title = "Install OpenVPN?" if is_fresh else "OpenVPN Update Available!"
        prompt_msg = f"OpenVPN v{latest_ver['version']} is available to be downloaded.\nDo you wish to install it now?" if is_fresh else f"OpenVPN v{latest_ver['version']} is now available to be downloaded!\nDo you wish to proceed?"
        if messagebox.askyesno(prompt_title, prompt_msg, icon="info"):
            version_str = latest_ver["version"]
            def run_openvpn():
                try:
                    ok = State.system_class.install_openvpn(State.send_command, msi_info=latest_ver)
                    if ok: State.successMessageBox(f"Successfully installed OpenVPN v{version_str}!", "NordWireConnect")
                    else: State.errorMessage("Failed to install OpenVPN.")
                except Exception as e: State.errorMessage(f"Unable to install OpenVPN due to an exception: {State.trace(e)}")
            State.addToThread(run_openvpn, ())
    except Exception as e: State.errorMessage(f"Unable to install OpenVPN due to an exception: {State.trace(e)}")
def prompt_protocol_updates(wg_update, ovpn_update, ovpn_is_fresh: bool=False):
    if wg_update: tkinter_install_wireguard_updates(wg_update)
    if ovpn_update: tkinter_install_openvpn_updates(ovpn_update, ovpn_is_fresh)
def check_for_protocol_updates():
    try:
        latest_wg = Account.get_latest_wireguard_version()
        current_wg = Account.get_current_wireguard_version()
        latest_ovpn = Account.get_latest_openvpn_version()
        current_ovpn = Account.get_current_openvpn_version()
        if not latest_wg and not latest_ovpn:
            State.errorMessage("Unable to check for protocol updates! Check your internet connection..")
            return
        wg_update = latest_wg if (isinstance(latest_wg, dict) and latest_wg.get("version") and (not current_wg or State.is_newer_version(latest_wg["version"], current_wg))) else None
        ovpn_update = latest_ovpn if (isinstance(latest_ovpn, dict) and latest_ovpn.get("version") and (not current_ovpn or State.is_newer_version(latest_ovpn["version"], current_ovpn))) else None
        if wg_update or ovpn_update: State.tk_root.after(100, prompt_protocol_updates, wg_update, ovpn_update, not current_ovpn)
        else: State.successMessageBox(f"All protocols are up to date! (WireGuard v{current_wg}, OpenVPN v{current_ovpn})", "NordWireConnect")
    except Exception as e: State.errorMessage(f"Unable to check for protocol updates due to an exception: {State.trace(e)}")
