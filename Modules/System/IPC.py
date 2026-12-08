"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import json
import hmac
import ctypes
import select
import socket
import struct
import typing
import secrets
import threading
import concurrent.futures

# Variables
IPC_REG_PATH = r"Software\NordWireConnect\IPC"
IPC_MAX_MSG_BYTES = 65536
IPC_READ_TIMEOUT = 5.0

class _MIB_TCPROW_OWNER_PID(ctypes.Structure):
    _fields_ = [("dwState", ctypes.c_uint32), ("dwLocalAddr", ctypes.c_uint32), ("dwLocalPort", ctypes.c_uint32), ("dwRemoteAddr", ctypes.c_uint32), ("dwRemotePort", ctypes.c_uint32), ("dwOwningPid", ctypes.c_uint32)]

# Runtime
def ipc_recv_exact(conn: socket.socket, n: int) -> bytes:
    chunks = bytearray()
    while len(chunks) < n:
        part = conn.recv(n - len(chunks))
        if not part: raise ConnectionError("IPC connection closed")
        chunks.extend(part)
    return bytes(chunks)
def ipc_recv_frame(conn: socket.socket, max_bytes: int=IPC_MAX_MSG_BYTES) -> dict:
    header = ipc_recv_exact(conn, 4)
    length = struct.unpack("!I", header)[0]
    if length == 0 or length > max_bytes: raise ValueError(f"Invalid IPC frame length: {length}")
    raw = ipc_recv_exact(conn, length)
    obj = json.loads(raw.decode("utf-8"))
    if not isinstance(obj, dict): raise ValueError("IPC payload must be a JSON object")
    return obj
def ipc_send_frame(conn: socket.socket, obj: dict):
    data = json.dumps(obj, separators=(",", ":")).encode("utf-8")
    conn.sendall(struct.pack("!I", len(data)) + data)
def _get_tcp_client_pid_win(peer_port: int, server_port: int) -> typing.Optional[int]:
    if os.name != "nt": return None
    try:
        iphlpapi = ctypes.windll.iphlpapi
        size = ctypes.c_uint32(0)
        iphlpapi.GetExtendedTcpTable(None, ctypes.byref(size), False, 2, 4, 0)
        if size.value < 4: return None
        buffer = (ctypes.c_ubyte * size.value)()
        if iphlpapi.GetExtendedTcpTable(buffer, ctypes.byref(size), False, 2, 4, 0) != 0: return None
        num_entries = ctypes.c_uint32.from_buffer(buffer).value
        row_size = ctypes.sizeof(_MIB_TCPROW_OWNER_PID)
        loopback_dw = int.from_bytes(socket.inet_aton("127.0.0.1"), "little")
        for i in range(num_entries):
            offset = 4 + i * row_size
            if offset + row_size > len(buffer): break
            row = _MIB_TCPROW_OWNER_PID.from_buffer(buffer, offset)
            if row.dwState == 5 and row.dwLocalAddr == loopback_dw and row.dwRemoteAddr == loopback_dw:
                lport = socket.ntohs(row.dwLocalPort & 0xFFFF)
                rport = socket.ntohs(row.dwRemotePort & 0xFFFF)
                if lport == peer_port and rport == server_port: return int(row.dwOwningPid)
    except Exception: pass
    return None
def _get_process_image_path_win(pid: int) -> typing.Optional[str]:
    if os.name != "nt" or not pid: return None
    h_proc = None
    kernel32 = ctypes.windll.kernel32
    kernel32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
    kernel32.OpenProcess.restype = ctypes.c_void_p
    kernel32.QueryFullProcessImageNameW.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_wchar_p, ctypes.POINTER(ctypes.c_uint32)]
    kernel32.QueryFullProcessImageNameW.restype = ctypes.c_int
    kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
    kernel32.CloseHandle.restype = ctypes.c_int
    try:
        h_proc = kernel32.OpenProcess(0x1000, False, int(pid))
        if not h_proc: return None
        path_buffer = ctypes.create_unicode_buffer(1024)
        size = ctypes.c_uint32(1024)
        if kernel32.QueryFullProcessImageNameW(h_proc, 0, path_buffer, ctypes.byref(size)): return path_buffer.value
    except Exception: pass
    finally:
        if h_proc:
            try: kernel32.CloseHandle(h_proc)
            except Exception: pass
    return None
def _get_pid_session_id_win(pid: int) -> typing.Optional[int]:
    if os.name != "nt" or not pid: return None
    try:
        sid = ctypes.c_uint32(0)
        kernel32 = ctypes.windll.kernel32
        kernel32.ProcessIdToSessionId.argtypes = [ctypes.c_uint32, ctypes.POINTER(ctypes.c_uint32)]
        kernel32.ProcessIdToSessionId.restype = ctypes.c_int
        if kernel32.ProcessIdToSessionId(int(pid), ctypes.byref(sid)): return int(sid.value)
    except Exception: pass
    return None
def _get_active_console_session_win() -> typing.Optional[int]:
    if os.name != "nt": return None
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.WTSGetActiveConsoleSessionId.argtypes = []
        kernel32.WTSGetActiveConsoleSessionId.restype = ctypes.c_uint32
        return int(kernel32.WTSGetActiveConsoleSessionId())
    except Exception: pass
    return None
def _win_publish_ipc_endpoint(port: int, token: str, pid: int):
    if os.name != "nt": return
    import winreg # type: ignore
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, IPC_REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
        winreg.SetValueEx(key, "Port", 0, winreg.REG_DWORD, int(port))
        winreg.SetValueEx(key, "Token", 0, winreg.REG_SZ, str(token))
        winreg.SetValueEx(key, "ServicePid", 0, winreg.REG_DWORD, int(pid))
def _win_clear_ipc_endpoint():
    if os.name != "nt": return
    import winreg # type: ignore
    try: winreg.DeleteKey(winreg.HKEY_LOCAL_MACHINE, IPC_REG_PATH)
    except OSError: pass
def _win_read_ipc_endpoint() -> typing.Optional[tuple[int, str]]:
    if os.name != "nt": return None
    import winreg # type: ignore
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, IPC_REG_PATH, 0, winreg.KEY_READ) as key:
            port, _ = winreg.QueryValueEx(key, "Port")
            token, _ = winreg.QueryValueEx(key, "Token")
            if isinstance(port, int) and 1 <= port <= 65535 and isinstance(token, str) and len(token) >= 32: return port, token
    except Exception: pass
    return None
class SecureIPCServer:
    def __init__(self, host: str="127.0.0.1", max_msg_bytes: int=IPC_MAX_MSG_BYTES, read_timeout: float=IPC_READ_TIMEOUT, allowed_exe_paths: list[str]=None, client_verifier=None, registry_publisher=None, socket_factory=None):
        self.host = host
        self.port = 0
        self.token = ""
        self.topics = {}
        self.max_msg_bytes = max_msg_bytes
        self.read_timeout = read_timeout
        self.allowed_norm_paths = {os.path.normcase(os.path.abspath(p)) for p in (allowed_exe_paths or []) if p}
        self._client_verifier = client_verifier
        self._registry_publisher = registry_publisher
        self._socket_factory = socket_factory
        self._srv_sock = None
        self._listener_thread = None
        self._executor = None
        self._running = False
        self._active_conns = set()
        self._conns_lock = threading.Lock()
    def subscribe(self, topic_name: str, callback): self.topics[topic_name] = callback
    def check_client_initial(self, conn: socket.socket, addr) -> tuple[bool, typing.Optional[int]]:
        if self._client_verifier is not None: return bool(self._client_verifier(conn, addr, self.port)), None
        if not isinstance(addr, tuple) or len(addr) < 2 or addr[0] != "127.0.0.1": return False, None
        if os.name != "nt": return False, None
        pid = _get_tcp_client_pid_win(int(addr[1]), self.port)
        if not pid: return False, None
        exe_path = _get_process_image_path_win(pid)
        if not exe_path: return False, None
        if self.allowed_norm_paths and os.path.normcase(os.path.abspath(exe_path)) not in self.allowed_norm_paths: return False, None
        active_session = _get_active_console_session_win()
        pid_session = _get_pid_session_id_win(pid)
        if active_session is not None and active_session != 0xFFFFFFFF and pid_session != active_session: return False, None
        return True, pid_session
    def _verify_client(self, conn: socket.socket, addr) -> bool: return self.check_client_initial(conn, addr)[0]
    def check_client_followup(self, conn: socket.socket, addr, pid_session: typing.Optional[int]) -> bool:
        if self._client_verifier is not None: return bool(self._client_verifier(conn, addr, self.port))
        if pid_session is None: return True
        active_session = _get_active_console_session_win()
        return not (active_session is not None and active_session != 0xFFFFFFFF and pid_session != active_session)
    def _publish(self):
        if self._registry_publisher is not None: self._registry_publisher("set", self.port, self.token, os.getpid())
        else: _win_publish_ipc_endpoint(self.port, self.token, os.getpid())
    def _unpublish(self):
        if self._registry_publisher is not None: self._registry_publisher("clear", 0, "", 0)
        else: _win_clear_ipc_endpoint()
    def listen(self):
        if self._running: return
        self.token = secrets.token_hex(32)
        sock = self._socket_factory() if self._socket_factory else socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            try: sock.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            except Exception: pass
        try: sock.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
        except Exception: pass
        sock.bind((self.host, 0))
        self.port = sock.getsockname()[1]
        sock.listen(32)
        self._srv_sock = sock
        self._publish()
        self._running = True
        self._executor = concurrent.futures.ThreadPoolExecutor(max_workers=25)
        self._listener_thread = threading.Thread(target=self._listen_loop, daemon=True)
        self._listener_thread.start()
    def _listen_loop(self):
        while self._running and self._srv_sock:
            try: rlist, _, _ = select.select([self._srv_sock], [], [], 0.5)
            except Exception: break
            if not rlist: continue
            try:
                conn, addr = self._srv_sock.accept()
                try: conn.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
                except Exception: pass
                self._executor.submit(self._handle_responding, conn, addr)
            except Exception: pass
    def _handle_responding(self, conn: socket.socket, addr=None):
        with self._conns_lock: self._active_conns.add(conn)
        try:
            with conn:
                try:
                    conn.settimeout(self.read_timeout)
                    ok, pid_session = self.check_client_initial(conn, addr)
                    if not ok: return
                    first_frame = True
                    while self._running:
                        if not first_frame: conn.settimeout(max(self.read_timeout, 15.0))
                        payload = ipc_recv_frame(conn, self.max_msg_bytes)
                        if not first_frame and not self.check_client_followup(conn, addr, pid_session): return
                        first_frame = False
                        token = payload.get("token")
                        if not isinstance(token, str) or not hmac.compare_digest(token, self.token): return
                        topic = payload.get("topic")
                        response = self.topics[topic](payload.get("data")) if topic in self.topics else None
                        ipc_send_frame(conn, {"topic": "_response", "data": response})
                except Exception: pass
        finally:
            with self._conns_lock: self._active_conns.discard(conn)
    def close(self):
        self._running = False
        self._unpublish()
        if self._srv_sock:
            try: self._srv_sock.close()
            except Exception: pass
            self._srv_sock = None
        with self._conns_lock: active = list(self._active_conns)
        for conn in active:
            try: conn.close()
            except Exception: pass
        if self._listener_thread and self._listener_thread.is_alive(): self._listener_thread.join(timeout=2.0)
        if self._executor is not None:
            self._executor.shutdown(wait=False)
            self._executor = None
class SecureIPCClient:
    def __init__(self, host: str="127.0.0.1", max_resp_bytes: int=1048576, endpoint_reader=None, socket_factory=None):
        self.host = host
        self.max_resp_bytes = max_resp_bytes
        self._endpoint_reader = endpoint_reader
        self._socket_factory = socket_factory
        self._cached_ep = None
        self._ep_lock = threading.Lock()
        self._io_lock = threading.Lock()
        self._conn = None
        self._conn_ep = None
    def _close_conn(self):
        if self._conn is not None:
            try: self._conn.close()
            except Exception: pass
            self._conn = None
            self._conn_ep = None
    def close(self):
        with self._io_lock: self._close_conn()
    def _get_endpoint(self, force: bool=False) -> typing.Optional[tuple[int, str]]:
        with self._ep_lock:
            if not force and self._cached_ep is not None: return self._cached_ep
            endpoint = self._endpoint_reader() if self._endpoint_reader is not None else _win_read_ipc_endpoint()
            if endpoint: self._cached_ep = endpoint
            else: self._cached_ep = None
            return endpoint
    def _connect(self, port: int, timeout: float) -> socket.socket:
        sock = self._socket_factory() if self._socket_factory else socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try: sock.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
        except Exception: pass
        if timeout: sock.settimeout(timeout)
        sock.connect((self.host, port))
        return sock
    def exists(self) -> bool:
        for attempt in range(2):
            endpoint = self._get_endpoint(force=(attempt > 0))
            if not endpoint: return False
            port, _ = endpoint
            try:
                with self._connect(port, 0.5): return True
            except Exception:
                with self._ep_lock: self._cached_ep = None
        return False
    def _exchange(self, sock: socket.socket, token: str, topic: str, data, timeout: float):
        if timeout: sock.settimeout(timeout)
        ipc_send_frame(sock, {"token": token, "topic": topic, "data": data})
        response = ipc_recv_frame(sock, self.max_resp_bytes)
        return response.get("data")
    def request(self, topic: str, data, timeout: float=5.0):
        with self._io_lock:
            if self._conn is not None and self._conn_ep is not None:
                try: return self._exchange(self._conn, self._conn_ep[1], topic, data, timeout)
                except (OSError, ConnectionError): self._close_conn()
                except Exception: self._close_conn(); return None
            for attempt in range(2):
                endpoint = self._get_endpoint(force=(attempt > 0))
                if not endpoint: return None
                port, token = endpoint
                sock = None
                try:
                    sock = self._connect(port, timeout)
                    res = self._exchange(sock, token, topic, data, timeout)
                    self._conn = sock
                    self._conn_ep = endpoint
                    return res
                except (OSError, ConnectionError):
                    if sock is not None:
                        try: sock.close()
                        except Exception: pass
                    with self._ep_lock: self._cached_ep = None
                    if attempt == 0: continue
                    return None
                except Exception:
                    if sock is not None:
                        try: sock.close()
                        except Exception: pass
                    return None
        return None
