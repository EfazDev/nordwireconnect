"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
from Modules.System import Security, IPC, Windows
from Modules.System.Security import (
    SYSTEM_BINARIES,
    ALLOWED_ELEVATED_FLAGS,
    OPENVPN_DOWNLOADS_URL,
    get_system32_dir,
    sys_exe,
    get_program_files_dir,
    get_program_data_dir,
    shell_run,
    lock_file_read_only,
    unlock_file_handle,
    is_reparse_point,
    get_authenticode_leaf_info,
    get_authenticode_signer,
    verify_authenticode_signature,
)
from Modules.System.IPC import (
    IPC_REG_PATH,
    IPC_MAX_MSG_BYTES,
    IPC_READ_TIMEOUT,
    ipc_recv_exact,
    ipc_recv_frame,
    ipc_send_frame,
    _get_tcp_client_pid_win,
    _get_process_image_path_win,
    _get_pid_session_id_win,
    _get_active_console_session_win,
    _win_publish_ipc_endpoint,
    _win_clear_ipc_endpoint,
    _win_read_ipc_endpoint,
    SecureIPCServer,
    SecureIPCClient,
)
from Modules.System.Windows import (
    pip_class,
    requests,
    nord_socket,
    SystemInterface,
    WindowsInterface,
    supported_systems,
    not_supported_txt,
)
if hasattr(Windows, "system"): system = Windows.system

# Runtime
def systemMessage(message: str): raise NotImplementedError
def mainMessage(message: str): raise NotImplementedError
def warnMessage(message: str): raise NotImplementedError
def successMessage(message: str): raise NotImplementedError
def errorMessage(message: str, title: str="Uh oh!"): raise NotImplementedError
def successMessageBox(message: str, title: str="Success!"): raise NotImplementedError
