"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import json
import time
import threading
import tkinter as tk
import concurrent.futures
from Modules import PyKits, System
from Modules.UI import WinTray, Updates, TrayMenu
from Modules.Core import State, ServerCache, Account
from Modules.Network import Networking, Connection, Monitor

# Runtime
def bind_system_messages():
    System.systemMessage, System.mainMessage, System.successMessage, System.warnMessage, System.successMessageBox, System.errorMessage = (
        State.systemMessage, State.mainMessage, State.successMessage, State.warnMessage, State.successMessageBox, State.errorMessage
    )
    WinTray.warnMessage, WinTray.errorMessage = State.warnMessage, State.errorMessage
def run_elevated_mode(mode: str):
    bind_system_messages()
    if mode == "uninstall":
        try: Updates.uninstall_app()
        except Exception as e: State.errorMessage(f"There was an error during Installation Handler: {State.trace(e)}"); sys.exit(1); return
    elif mode == "start-service":
        try:
            if not State.pip_class.getIfRunningWindowsAdmin():
                State.system_class.relaunch_as_admin("-start-nord-wire-connect-service")
                sys.exit(0)
                return
            State.system_class.setup_startup_service()
            sys.exit(0)
        except Exception as e: State.errorMessage(f"Failed starting NordWireConnect service: {State.trace(e)}"); sys.exit(1)
    elif mode == "reset-network":
        try:
            if not State.pip_class.getIfRunningWindowsAdmin():
                State.system_class.relaunch_as_admin("-reset-nord-wire-connect-networking")
                sys.exit(0)
                return
            State.system_class.reset_networking(elevated_exec=True)
            sys.exit(0)
        except Exception as e: State.errorMessage(f"Failed resetting networking: {State.trace(e)}"); sys.exit(1)
def load_saved_session():
    State.mainMessage("Loading Configuration..")
    try:
        State.load_configuration()
        Networking.load_dns_ip_cache(force=True)
        session_path = os.path.join(State.app_data_path, "NordSessionData.json")
        if os.path.exists(session_path):
            with open(session_path, "r", encoding="utf-8") as f: saved_session = json.load(f)
            if isinstance(saved_session, dict):
                for key, val in saved_session.items():
                    if val is None and key in ("connection_text", "download_data_usage", "upload_data_usage", "server_health", "session_time", "connected"): continue
                    if key in ("connected", "post_quantum") and not isinstance(val, bool): continue
                    if key == "pq_version" and val is not None and (not isinstance(val, int) or isinstance(val, bool)): continue
                    if key == "session_time" and (not isinstance(val, (int, float)) or isinstance(val, bool)): continue
                    if key in ("connection_text", "download_data_usage", "upload_data_usage", "server_health") and not isinstance(val, str): continue
                    State.session_data[key] = val
        legacy_status = os.path.join(State.app_data_path, "ConnectionStatus")
        if os.path.exists(legacy_status):
            try: os.remove(legacy_status)
            except Exception: pass
    except Exception as e: State.warnMessage(f"Configuration/session recovery warning: {State.trace(e)}")
def clear_hanging_tunnel():
    State.mainMessage("Checking for hanging tunnels..")
    try:
        if not Networking.tunnel_check(timeout=2.0) and State.send_command("connection-status", timeout=5).get("active") == True:
            State.mainMessage("Clearing unresponsive WireGuard tunnel from previous boot..")
            Connection.disconnect(only_disconnect=True)
            recover_deadline = time.monotonic() + 5.0
            while time.monotonic() < recover_deadline and not Networking.tunnel_check(timeout=1.0): time.sleep(0.25)
    except Exception as e: State.warnMessage(f"Warning while checking hanging connections: {State.trace(e)}")
def sync_account_and_plan():
    if not State.config_data.get("access_token"): return
    try:
        if Networking.wait_until_connected(max_wait=20.0):
            decrypted_token = State.decode_data("access_token", State.config_data["access_token"])
            ok = Account.fetch_and_cache_credentials(decrypted_token)
            if not ok and not State.private_key: State.errorMessage("Unable to get NordVPN credentials. Is your Access Token valid?")
            Account.refresh_plan_info(force=False, quiet=True)
    except Exception as e: State.warnMessage(f"Background credential/plan sync failed: {State.trace(e)}")
def background_startup_sync():
    tasks = (
        lambda: Networking.refresh_user_insights(force=False),
        Networking.warm_nord_dns_cache,
        sync_account_and_plan,
        lambda: ServerCache.run_cache(force=False),
    )
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        futures = [pool.submit(task) for task in tasks]
        for future in futures:
            try: future.result()
            except Exception: pass
def app():
    if State.main_os not in System.supported_systems:
        State.errorMessage(System.not_supported_txt)
        sys.exit(1)
        return
    if "-uninstall-nord-wire-connect" in sys.argv: run_elevated_mode("uninstall"); return
    if "-start-nord-wire-connect-service" in sys.argv: run_elevated_mode("start-service"); return
    if "-reset-nord-wire-connect-networking" in sys.argv: run_elevated_mode("reset-network"); return

    os.makedirs(State.app_data_path, exist_ok=True)
    State.debug_mode = State.read_early_debug_mode()
    if State.debug_mode: State.system_class.enable_debug_console(f"NordWireConnect v{State.version} - Debugging")
    State.setup_logging()
    State.systemMessage(f"{'-'*5:^5} NordWireConnect v{State.version} {'-'*5:^5}")

    WinTray.enable_dpi_awareness()
    State.mainMessage("Starting Tkinter Library..")
    State.tk_root = tk.Tk()
    State.tk_root.withdraw()
    State.tk_root.bind("<<UIQueue>>", lambda event: Updates.drain_ui_queue())
    if State.debug_mode: State.warnMessage("Debug Mode is enabled and console window should be visible if you can see this!")

    State.mainMessage("Checking for Other Existing NordWireConnect Instances..")
    State.one_instance_lock = PyKits.Lock(os.path.join(State.app_data_path, "OneInstanceLock"))
    if State.one_instance_lock.exists():
        State.errorMessage("Another instance of NordWireConnect is already running. Exiting now.")
        sys.exit(1)
        return
    try: State.one_instance_lock.acquire()
    except Exception as e: State.errorMessage(f"There was an error trying to acquire instance lock: {State.trace(e)}"); sys.exit(1); return

    load_saved_session()
    State.mainMessage("Verifying Service Status..")
    if not State.system_class.service_exists():
        State.mainMessage("NordWireConnectService is not running. Attempting to start it now..")
        State.system_class.start_service()
    if State.config_data.get("last_version") != State.version:
        Updates.setup_shortcuts()
        State.config_data["last_version"] = State.version
        State.save_configuration()
    State.send_command("ui-opening", timeout=5)
    clear_hanging_tunnel()

    if State.config_data.get("encrypted_private_key"):
        try: State.private_key = State.decode_data("private_key", State.config_data["encrypted_private_key"])
        except Exception: State.private_key = None

    try:
        State.mainMessage("Creating Tray App..")
        icon_path = os.path.join(State.program_files, "Resources", "app_icon.ico")
        State.pystray_icon = WinTray.Icon("NordWireConnect", icon_path, "NordWireConnect", menu=TrayMenu.build_tray_menu())
    except Exception as e: State.errorMessage(f"Unable to run app. Exception: {State.trace(e)}"); sys.exit(1); return

    try:
        State.mainMessage("Finishing app load!")
        State.apply_window_icon(State.tk_root, True)
        State.pystray_icon.run_detached(State.unicon(Updates.setup))
        threading.Thread(target=background_startup_sync, daemon=True).start()
        State.addToThread(Connection.connect_session, (), connection=True)
        threading.Thread(target=Updates.worker, daemon=True).start()
        threading.Thread(target=Monitor.connection_monitor_loop, daemon=True).start()
        State.tk_root.after(0, Monitor.update_ui_timer)
        if State.config_data.get("check_for_updates", True) == True: threading.Thread(target=Account.auto_check_for_updates, daemon=True).start()
        State.tk_root.after(1000, Updates.poll_ui_queue)
        tk.mainloop()
    except Exception as e: State.errorMessage(f"Unable to run app. Exception: {State.trace(e)}"); sys.exit(1); return
if __name__ == "__main__": app()
