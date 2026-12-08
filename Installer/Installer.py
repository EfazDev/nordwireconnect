"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import time
import ctypes
import shutil
import typing
import logging
import secrets
import zipfile
import datetime
import platform
import threading
import subprocess
import win32api # type: ignore
import win32con # type: ignore
repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if repo_root not in sys.path: sys.path.insert(0, repo_root)
from Modules import PyKits

# Variables
def get_system32_dir() -> str:
    if os.name == "nt":
        try:
            path_buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.kernel32.GetSystemDirectoryW(path_buffer, 512) > 0 and path_buffer.value: return path_buffer.value
        except Exception: pass
        return r"C:\Windows\System32"
    return "/usr/bin"
def sys_exe(name: str) -> str:
    exe_name = name if name.lower().endswith(".exe") else f"{name}.exe"
    return os.path.join(get_system32_dir(), exe_name)
def get_program_files_dir() -> str:
    if os.name == "nt":
        try:
            path_buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.shell32.SHGetFolderPathW(0, 0x0026, None, 0, path_buffer) == 0 and path_buffer.value: return path_buffer.value
        except Exception: pass
        return r"C:\Program Files"
    return "/opt"
def is_reparse_point(path: str) -> bool:
    if not path: return False
    if os.name == "nt":
        try:
            kernel32 = ctypes.windll.kernel32
            kernel32.GetFileAttributesW.argtypes = [ctypes.c_wchar_p]
            kernel32.GetFileAttributesW.restype = ctypes.c_uint32
            attrs = kernel32.GetFileAttributesW(path)
            return attrs != 0xFFFFFFFF and (attrs & 0x0400) != 0
        except Exception: return False
    return os.path.islink(path)
pip_class = PyKits.pip()
terminal = PyKits.Terminal()
main_os = platform.system()
pre_program_files = get_program_files_dir()
program_files = os.path.join(pre_program_files, "NordWireConnect")
installer_logs = os.path.join(program_files, "Logs")
cur_path = os.path.dirname(os.path.abspath(__file__))
version = "1.5.0u"

# Logging and Messages
def systemMessage(message: str): terminal.print_ansi(message, PyKits.Terminal.hex_to_ansi("#3E5FFF"))
def mainMessage(message: str): terminal.print_ansi(message, 15)
def errorMessage(message: str, title: str="Uh oh!"): 
    terminal.print_ansi(message, 9)
    if title == "": title = "NordWireConnect"
    elif title != "NordWireConnect": title = f"NordWireConnect: {title}"
    def a(): ctypes.windll.user32.MessageBoxW(0, message, title, 0x0 | 0x10)
    threading.Thread(target=a, daemon=True).start()
def warnMessage(message: str): terminal.print_ansi(message, 11)
def successMessage(message: str): terminal.print_ansi(message, 10)
def prune_old_logs(log_path: str, prefix: str, keep: int=15):
    try:
        entries = [os.path.join(log_path, f) for f in os.listdir(log_path) if f.startswith(prefix) and f.endswith(".log") and not is_reparse_point(os.path.join(log_path, f))]
        if len(entries) > keep:
            entries.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            for stale in entries[keep:]:
                try:
                    if not is_reparse_point(stale): os.remove(stale)
                except Exception: pass
    except Exception: pass
def setup_logging():
    global terminal
    handler_name = "Installer"
    log_path = installer_logs
    if hasattr(sys.stdout, "reconfigure"):
        try: sys.stdout.reconfigure(encoding="utf-8")
        except Exception: pass
    if is_reparse_point(program_files) or is_reparse_point(log_path): return
    try:
        if not os.path.exists(log_path): os.makedirs(log_path, mode=0o755, exist_ok=True)
        prune_old_logs(log_path, f"NordWireConnect_{handler_name}_", keep=15)
        generated_file_name = f"NordWireConnect_{handler_name}_{datetime.datetime.now().strftime('%B_%d_%Y_%H_%M_%S_%f')}.log"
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
    except PermissionError: pass

# Installer
def get_if_compiled() -> bool: return bool(getattr(sys, "frozen", False) or "__compiled__" in globals())
def get_outer_executable() -> str: return os.path.abspath(sys.argv[0]) if get_if_compiled() else os.path.abspath(sys.executable)
def relaunch_as_admin():
    target_exe = get_outer_executable()
    ctypes.windll.shell32.ShellExecuteW(
        None,
        "runas",
        target_exe,
        "",
        None,
        1
    )
    sys.exit(0)
def extract_zip_safely(zip_path: str, dest_dir: str, required_files: tuple[str, ...]) -> bool:
    if os.path.exists(dest_dir): shutil.rmtree(dest_dir, ignore_errors=True)
    os.makedirs(dest_dir, exist_ok=True)
    dest_abs = os.path.abspath(dest_dir)
    try:
        with zipfile.ZipFile(zip_path, "r") as archive:
            members = archive.infolist()
            for info in members:
                if (info.external_attr >> 16) & 0o170000 == 0o120000: raise ValueError(f"Symlink in zip rejected: {info.filename}")
                entry_name = info.filename.replace("\\", "/")
                parts = [part for part in entry_name.split("/") if part]
                if entry_name.startswith("/") or ":" in entry_name or ".." in parts: raise ValueError(f"Unsafe zip path rejected: {info.filename}")
                target_abs = os.path.abspath(os.path.join(dest_abs, *parts)) if parts else dest_abs
                if os.path.commonpath([dest_abs, target_abs]) != dest_abs: raise ValueError(f"Zip-Slip path rejected: {info.filename}")
            for info in members:
                entry_name = info.filename.replace("\\", "/")
                parts = [part for part in entry_name.split("/") if part]
                if not parts: continue
                target_abs = os.path.abspath(os.path.join(dest_abs, *parts))
                if info.is_dir(): os.makedirs(target_abs, exist_ok=True); continue
                os.makedirs(os.path.dirname(target_abs), exist_ok=True)
                with archive.open(info, "r") as source_stream, open(target_abs, "wb") as dest_stream: shutil.copyfileobj(source_stream, dest_stream)
        if not all(os.path.isfile(os.path.join(dest_abs, req_file)) for req_file in required_files):
            required_set = set(required_files)
            for root, _, files in os.walk(dest_abs):
                if required_set.issubset(set(files)):
                    for item in os.listdir(root):
                        shutil.move(os.path.join(root, item), os.path.join(dest_abs, item))
                    break
        return all(os.path.isfile(os.path.join(dest_abs, req_file)) for req_file in required_files)
    except Exception as e:
        errorMessage(f"Safe archive extraction failed: {e}")
        return False
def install():
    outer_exe = os.path.normcase(os.path.abspath(get_outer_executable()))
    install_prefix = os.path.normcase(os.path.abspath(program_files)) + os.sep
    if not outer_exe.startswith(install_prefix):
        if not pip_class.getIfRunningWindowsAdmin():
            mainMessage("Please relaunch this program as Admin to continue installation!")
            relaunch_as_admin()
            return
        os.chdir(get_system32_dir())
        
        # Unzip Install Files
        mainMessage("Exporting Installation Files..")
        bundle_dir = os.path.dirname(os.path.abspath(__file__))
        zip_file = os.path.join(bundle_dir, "NordWireConnect.zip")
        os.makedirs(program_files, exist_ok=True)
        staging_name = f".staging_{secrets.token_hex(8)}"
        staging_dir = os.path.join(program_files, staging_name)
        no_win = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            if not extract_zip_safely(zip_file, staging_dir, ("NordWireConnect.exe",)):
                errorMessage("Unable to unzip NordWireConnect installation zip.")
                return
            
            # Check for Installation and Prepare
            mainMessage("Preparing for installation..")
            subprocess.run([sys_exe("sc.exe"), "stop", "NordWireConnectService"], capture_output=True, creationflags=no_win, stdin=subprocess.DEVNULL)
            subprocess.run([sys_exe("taskkill.exe"), "/IM", "NordWireConnectService.exe", "/F"], capture_output=True, creationflags=no_win, stdin=subprocess.DEVNULL)
            subprocess.run([sys_exe("taskkill.exe"), "/IM", "NordWireConnect.exe", "/F"], capture_output=True, creationflags=no_win, stdin=subprocess.DEVNULL)
            time.sleep(3)
            for entry in os.listdir(program_files):
                if entry.lower() in ("logs", "data", staging_name.lower()): continue
                entry_path = os.path.join(program_files, entry)
                try:
                    if os.path.isdir(entry_path): shutil.rmtree(entry_path, ignore_errors=True)
                    else: os.remove(entry_path)
                except Exception: pass
            
            # Copy Install Files
            mainMessage("Copying Installation Files..")
            shutil.copytree(os.path.join(bundle_dir, "Resources"), os.path.join(program_files, "Resources"), dirs_exist_ok=True) 
            shutil.copytree(staging_dir, program_files, dirs_exist_ok=True)

            # Create Service
            mainMessage("Creating NordWireConnect Service..")
            subprocess.run([sys_exe("sc.exe"), "delete", "NordWireConnectService"], capture_output=True, check=False, creationflags=no_win, stdin=subprocess.DEVNULL)
            subprocess.run(
                [sys_exe("sc.exe"), "create", "NordWireConnectService", "binPath=", f"\"{os.path.join(program_files, 'NordWireConnect.exe')}\" --service", "start=", "auto"],
                shell=False,
                check=True,
                creationflags=no_win,
                stdin=subprocess.DEVNULL
            )

            # Start Service
            mainMessage("Starting NordWireConnect Service..")
            subprocess.run([sys_exe("sc.exe"), "start", "NordWireConnectService"], capture_output=True, creationflags=no_win, stdin=subprocess.DEVNULL)

            # Finalize and Setup Registry
            mainMessage("Setting up registry..")
            setup_registry()
            successMessage("DONE! This window will close in 3 seconds..")
            time.sleep(3)
            sys.exit(0)
        finally:
            if os.path.exists(staging_dir): shutil.rmtree(staging_dir, ignore_errors=True)
def setup_registry():
    try:
        mainMessage("Marking Program Installation into Windows..")
        app_reg_path = "Software\\NordWireConnect"
        app_key = win32api.RegCreateKey(win32con.HKEY_LOCAL_MACHINE, app_reg_path)
        win32api.RegSetValueEx(app_key, "InstallPath", 0, win32con.REG_SZ, program_files)
        win32api.RegSetValueEx(app_key, "Installed", 0, win32con.REG_DWORD, 1)
        win32api.RegCloseKey(app_key)
        registry_path = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\NordWireConnect"
        registry_key = win32api.RegCreateKey(win32con.HKEY_LOCAL_MACHINE, registry_path)
        win32api.RegSetValueEx(registry_key, "UninstallString", 0, win32con.REG_SZ, f"\"{os.path.join(program_files, 'NordWireConnect.exe')}\" -uninstall-nord-wire-connect")
        win32api.RegSetValueEx(registry_key, "DisplayName", 0, win32con.REG_SZ, "NordWireConnect")
        win32api.RegSetValueEx(registry_key, "DisplayVersion", 0, win32con.REG_SZ, version)
        win32api.RegSetValueEx(registry_key, "DisplayIcon", 0, win32con.REG_SZ, os.path.join(program_files, "Resources", "app_icon.ico"))
        win32api.RegSetValueEx(registry_key, "InstallLocation", 0, win32con.REG_SZ, program_files)
        win32api.RegSetValueEx(registry_key, "Publisher", 0, win32con.REG_SZ, "EfazDev")
        win32api.RegSetValueEx(registry_key, "EstimatedSize", 0, win32con.REG_DWORD, min(get_folder_size(program_files, formatWithAbbreviation=False) // 1024, 0xFFFFFFFF))
        win32api.RegCloseKey(registry_key)
    except Exception as e: errorMessage(f"Unable to setup registry: {str(e)}")
def format_size(size_bytes: int) -> str:
    if size_bytes == 0: return "0 Bytes"
    size_units = ["Bytes", "KB", "MB", "GB", "TB"]
    unit_index = 0
    while size_bytes >= 1024 and unit_index < len(size_units) - 1: size_bytes /= 1024; unit_index += 1
    return f"{size_bytes:.2f} {size_units[unit_index]}"
def get_folder_size(folder_path: str, formatWithAbbreviation: bool=True) -> typing.Union[str, int]:
    total_size = 0
    stack = [folder_path]
    while stack:
        current = stack.pop()
        try:
            with os.scandir(current) as it:
                for entry in it:
                    try:
                        if entry.is_file(follow_symlinks=False): total_size += entry.stat(follow_symlinks=False).st_size
                        elif entry.is_dir(follow_symlinks=False): stack.append(entry.path)
                    except Exception: pass
        except Exception: pass
    if formatWithAbbreviation == True: return format_size(total_size)
    else: return total_size

# Main Runtime
def app():
    global cur_path
    setup_logging()
    systemMessage(f"{'-'*5:^5} NordWireConnect v{version} {'-'*5:^5}")

    # Only for Windows
    if main_os != "Windows":
        errorMessage("NordWireConnect is only supported on Windows.")
        sys.exit(1)
        return
    
    # Prepare NordWireConnect
    cur_path = os.path.dirname(get_outer_executable())

    try: install()
    except Exception as e: errorMessage(f"There was an error during Installation Handler: {str(e)}"); sys.exit(1); return
if __name__ == "__main__": app()