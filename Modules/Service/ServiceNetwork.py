"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import time
import base64
import typing
import tempfile
import ipaddress
from Modules import System
from Modules.Service import TunnelConfig
if os.name == "nt":
    import winreg # type: ignore
    import win32ts # type: ignore
    import win32api # type: ignore
    import win32con # type: ignore
    import win32event # type: ignore
    import win32service # type: ignore
    SERVICE_RUNNING = win32service.SERVICE_RUNNING
else:
    winreg = None
    win32ts = None
    win32api = None
    win32con = None
    win32event = None
    win32service = None
    SERVICE_RUNNING = 4

# Variables
ipv6_reject_rule_name = "NordWireConnect_InstantRejectIPv6"
nrpt_reg_path = r"SYSTEM\CurrentControlSet\Services\Dnscache\Parameters\DnsPolicyConfig\NordWireConnect"
default_ipv6_reject_split = "1::/16,2::/15,4::/14,8::/13,10::/12,20::/11,40::/10,80::/9,100::/8,200::/7,400::/6,800::/5,1000::/4,2000::/3,4000::/2,8000::/2,c000::/3,e000::/4,f000::/5,f800::/6,fe00::/9,fec0::/10"
default_ipv6_reject_full = default_ipv6_reject_split + ",fc00::/7"
sanitize_nrpt_dns_servers = TunnelConfig.sanitize_nrpt_dns_servers
last_ipv6_reject_state = None

# Runtime
def sanitize_ipv6_cidrs(raw_cidrs: str, split_lan: bool=False) -> str:
    valid = []
    if isinstance(raw_cidrs, str) and raw_cidrs.strip():
        for token_str in raw_cidrs.split(","):
            token = token_str.strip()
            if not token: continue
            try:
                net = ipaddress.ip_network(token, strict=False)
                if net.version == 6 and net.prefixlen >= 1: valid.append(str(net))
            except Exception: pass
    if valid: return ",".join(valid)
    return default_ipv6_reject_split if split_lan else default_ipv6_reject_full
def set_nrpt_dns_lock(enabled: bool, raw_dns: str=None, flush_dns: bool=True) -> bool:
    ok = True
    if enabled:
        servers = sanitize_nrpt_dns_servers(raw_dns)
        if servers:
            try:
                with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, nrpt_reg_path, 0, winreg.KEY_SET_VALUE) as key:
                    winreg.SetValueEx(key, "Version", 0, winreg.REG_DWORD, 2)
                    winreg.SetValueEx(key, "ConfigOptions", 0, winreg.REG_DWORD, 8)
                    winreg.SetValueEx(key, "Name", 0, winreg.REG_MULTI_SZ, ["."])
                    winreg.SetValueEx(key, "GenericDNSServers", 0, winreg.REG_SZ, servers)
            except Exception: ok = False
        else:
            ok = False
            try: winreg.DeleteKey(winreg.HKEY_LOCAL_MACHINE, nrpt_reg_path)
            except OSError: pass
    else:
        try: winreg.DeleteKey(winreg.HKEY_LOCAL_MACHINE, nrpt_reg_path)
        except OSError: pass
    if flush_dns:
        try: System.shell_run(["ipconfig", "/flushdns"], timeout=5)
        except Exception: pass
    return ok
def set_ipv6_instant_reject(enabled: bool, split_lan: bool=False, raw_cidrs: str=None, flush_dns: bool=True, force: bool=False) -> bool:
    global last_ipv6_reject_state
    remote_ips = sanitize_ipv6_cidrs(raw_cidrs, split_lan=split_lan) if enabled else ""
    target_state = (True, remote_ips) if enabled else (False, "")
    if not force and last_ipv6_reject_state is not None and last_ipv6_reject_state == target_state: return True
    try: System.shell_run(["netsh", "advfirewall", "firewall", "delete", "rule", f"name={ipv6_reject_rule_name}"], timeout=6)
    except Exception: pass
    ok = True
    if enabled:
        try:
            result = System.shell_run(["netsh", "advfirewall", "firewall", "add", "rule", f"name={ipv6_reject_rule_name}", "dir=out", "action=block", "enable=yes", "profile=any", f"remoteip={remote_ips}"], timeout=8)
            ok = result.returncode == 0
        except Exception: ok = False
        try:
            prefix_res = System.shell_run(["netsh", "interface", "ipv6", "set", "prefixpolicy", "::ffff:0:0/96", "45", "4"], timeout=6)
            if prefix_res.returncode != 0: System.shell_run(["netsh", "interface", "ipv6", "add", "prefixpolicy", "::ffff:0:0/96", "45", "4"], timeout=6)
        except Exception: pass
    else:
        try:
            prefix_res = System.shell_run(["netsh", "interface", "ipv6", "set", "prefixpolicy", "::ffff:0:0/96", "35", "4"], timeout=6)
            if prefix_res.returncode != 0: System.shell_run(["netsh", "interface", "ipv6", "add", "prefixpolicy", "::ffff:0:0/96", "35", "4"], timeout=6)
        except Exception: pass
    if flush_dns:
        try: System.shell_run(["ipconfig", "/flushdns"], timeout=5)
        except Exception: pass
    if ok or not enabled: last_ipv6_reject_state = target_state
    return ok
def openvpn_has_default_route() -> bool:
    try:
        output = System.shell_run(["route", "print", "-4"], timeout=5).stdout or ""
        has_lo, has_hi = False, False
        for line in output.splitlines():
            parts = line.split()
            if len(parts) >= 2 and parts[1] == "128.0.0.0":
                if parts[0] == "0.0.0.0": has_lo = True
                elif parts[0] == "128.0.0.0": has_hi = True
        return has_lo and has_hi
    except Exception: return False
def set_tunnel_mtu(mtu_val: int, tunnel_name: str="NordWireConnect") -> bool:
    if not isinstance(mtu_val, int) or isinstance(mtu_val, bool) or not (1280 <= mtu_val <= 1500): return False
    safe_name = TunnelConfig.sanitize_tunnel_name(tunnel_name)
    try:
        result = System.shell_run(["netsh", "interface", "ipv4", "set", "subinterface", safe_name, f"mtu={mtu_val}", "store=active"], timeout=6)
        return result.returncode == 0
    except Exception: return False
def set_tunnel_psk(windows_service, public_key: str, preshared_key: str, tunnel_name: str="NordWireConnect") -> bool:
    if not isinstance(public_key, str) or not isinstance(preshared_key, str): return False
    pub_key = public_key.strip()
    psk = preshared_key.strip()
    try:
        if len(base64.b64decode(pub_key, validate=True)) != 32 or len(base64.b64decode(psk, validate=True)) != 32: return False
    except Exception: return False
    safe_name = TunnelConfig.sanitize_tunnel_name(tunnel_name)
    psk_path = None
    try:
        TunnelConfig.ensure_system_only_dir(TunnelConfig.secure_runtime_dir)
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", delete=False, dir=TunnelConfig.secure_runtime_dir, prefix="nwc_psk_", suffix=".key") as temp_file:
            temp_file.write(psk + "\n")
            psk_path = temp_file.name
        result = windows_service.run_wireguard_command(["set", safe_name, "peer", pub_key, "preshared-key", psk_path], timeout=10)
        return result.returncode == 0
    except Exception: return False
    finally:
        if psk_path and os.path.exists(psk_path):
            try:
                with open(psk_path, "wb") as wipe_file: wipe_file.write(b"\x00" * 64)
            except Exception: pass
            try: os.remove(psk_path)
            except Exception: pass
def get_tunnel_stats(windows_service, tunnel_name: str="NordWireConnect") -> dict:
    svc_state = windows_service.get_service_state(f"WireGuardTunnel${tunnel_name}")
    service_running = svc_state == SERVICE_RUNNING
    if not service_running: return {"suc": True, "service_running": False, "active": False, "has_handshake": False, "handshake_age": None, "latest_handshake": 0, "rx_bytes": 0, "tx_bytes": 0}
    try:
        wg_dump = windows_service.run_wireguard_command(["show", tunnel_name, "dump"])
        if wg_dump.returncode == 0 and wg_dump.stdout.strip():
            lines = wg_dump.stdout.strip().splitlines()
            if len(lines) >= 2:
                peer_parts = lines[1].split("\t")
                if len(peer_parts) >= 7:
                    latest_hs = int(peer_parts[4])
                    rx_bytes = int(peer_parts[5])
                    tx_bytes = int(peer_parts[6])
                    hs_age = max(0.0, time.time() - latest_hs) if latest_hs > 0 else None
                    has_hs = latest_hs > 0
                    active = has_hs and (hs_age is not None and hs_age < 210.0)
                    return {"suc": True, "service_running": True, "active": active, "has_handshake": has_hs, "handshake_age": round(hs_age, 1) if hs_age is not None else None, "latest_handshake": latest_hs, "rx_bytes": rx_bytes, "tx_bytes": tx_bytes}
    except Exception: pass
    try:
        wg_check = windows_service.run_wireguard_command(["show", tunnel_name])
        output = (wg_check.stdout or "").strip().lower()
    except Exception: output = ""
    has_hs = ("latest handshake" in output) and ("latest handshake: never" not in output)
    return {"suc": True, "service_running": True, "active": has_hs, "has_handshake": has_hs, "handshake_age": 0.0 if has_hs else None, "latest_handshake": 0, "rx_bytes": 0, "tx_bytes": 0}
def extract_default_route_indexes(route_output: str) -> set[str]:
    indexes = set()
    for line in route_output.splitlines():
        lower_line = line.lower()
        if "nordwireconnect" in lower_line or "wireguard" in lower_line: continue
        if "0.0.0.0/0" not in line and "::/0" not in line: continue
        parts = line.split()
        for i, token in enumerate(parts):
            if token in ("0.0.0.0/0", "::/0") and i + 1 < len(parts):
                candidate = parts[i + 1]
                if candidate.isdigit(): indexes.add(candidate)
                break
    return indexes
def check_for_unbricks(idx: str) -> tuple[bool, bool]:
    fix_v4, fix_v6 = False, False
    out4 = System.shell_run(["netsh", "interface", "ipv4", "show", "interface", idx]).stdout.lower()
    for line in out4.splitlines():
        if ("weak host sends" in line or "weak host receives" in line or "forwarding" in line) and "enabled" in line:
            fix_v4 = True
            break
    out6 = System.shell_run(["netsh", "interface", "ipv6", "show", "interface", idx]).stdout.lower()
    for line in out6.splitlines():
        if ("weak host sends" in line or "weak host receives" in line or "forwarding" in line) and "enabled" in line:
            fix_v6 = True
            break
    return fix_v4, fix_v6
def unbrick_default_adapters():
    route4 = System.shell_run(["netsh", "interface", "ipv4", "show", "route"]).stdout
    route6 = System.shell_run(["netsh", "interface", "ipv6", "show", "route"]).stdout
    for idx in extract_default_route_indexes(route4 + "\n" + route6):
        fix_v4, fix_v6 = check_for_unbricks(idx)
        if fix_v4: System.shell_run(["netsh", "interface", "ipv4", "set", "interface", idx, "forwarding=disabled", "weakhostsend=disabled", "weakhostreceive=disabled"])
        if fix_v6: System.shell_run(["netsh", "interface", "ipv6", "set", "interface", idx, "forwarding=disabled", "weakhostsend=disabled", "weakhostreceive=disabled"])
def wait_for_service(windows_service, name: str, timeout: int=15, status: int=SERVICE_RUNNING) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if windows_service.get_service_state(name) == status: return True
        time.sleep(0.2)
    return windows_service.get_service_state(name) == status
def cleanup_orphaned_openvpn(windows_service, kill_pid: bool=True):
    pid_path = TunnelConfig.secure_ovpn_pid_path
    if not os.path.isfile(pid_path) or System.is_reparse_point(pid_path): return
    pid_val = None
    try:
        with open(pid_path, "r", encoding="utf-8") as pid_file: raw_pid = pid_file.read().strip()
        if raw_pid.isdigit(): pid_val = int(raw_pid)
    except Exception: pid_val = None
    if kill_pid and pid_val and pid_val > 0 and os.name == "nt":
        try:
            exe = System._get_process_image_path_win(pid_val)
            if exe and os.path.normcase(os.path.abspath(exe)) == os.path.normcase(os.path.abspath(windows_service.openvpn_exe)):
                proc_handle = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE, False, pid_val)
                try:
                    win32api.TerminateProcess(proc_handle, 0)
                    win32event.WaitForSingleObject(proc_handle, 2000)
                finally: win32api.CloseHandle(proc_handle)
        except Exception: pass
    try: os.remove(pid_path)
    except Exception: pass
def find_exe_pid_in_session(expected_exe_path: str, session_id: int) -> typing.Optional[int]:
    if os.name != "nt" or not expected_exe_path: return None
    expected_norm = os.path.normcase(os.path.abspath(expected_exe_path))
    procs = System.pip_class._snapshot_windows_processes()
    if not procs: return None
    for pid, _ in procs:
        try:
            if win32ts.ProcessIdToSessionId(int(pid)) != session_id: continue
            exe = System._get_process_image_path_win(int(pid))
            if exe and os.path.normcase(os.path.abspath(exe)) == expected_norm: return int(pid)
        except Exception: continue
    return None
def is_exe_running_in_session(expected_exe_path: str, session_id: int) -> bool: return find_exe_pid_in_session(expected_exe_path, session_id) is not None
