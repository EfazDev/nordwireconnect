"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import re
import base64
import typing
import ipaddress
from Modules import System

# Variables
program_files = System.get_program_files_dir()
app_install_dir = os.path.join(program_files, "NordWireConnect")
secure_data_dir = os.path.join(app_install_dir, "Data")
secure_tunnels_dir = os.path.join(secure_data_dir, "Tunnels")
secure_runtime_dir = os.path.join(secure_data_dir, "Runtime")
secure_conf_path = os.path.join(secure_tunnels_dir, "NordWireConnect.conf")
secure_ovpn_conf_path = os.path.join(secure_tunnels_dir, "NordWireConnect.ovpn")
secure_ovpn_auth_path = os.path.join(secure_tunnels_dir, "NordWireConnect.auth")
secure_ovpn_status_path = os.path.join(secure_runtime_dir, "openvpn.status")
secure_ovpn_pid_path = os.path.join(secure_runtime_dir, "openvpn.pid")
ovpn_host_re = re.compile(r"^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)*\.nordvpn\.com$")
pem_b64_re = re.compile(r"^[A-Za-z0-9+/=]{1,128}$")
pem_hex_re = re.compile(r"^[0-9a-fA-F]{1,128}$")

# Runtime
def format_wg_bytes(n: int) -> str:
    val = float(n)
    for unit in ("B", "KiB", "MiB", "GiB", "TiB", "PiB"):
        if abs(val) < 1024.0: return f"{val:.2f} {unit}"
        val /= 1024.0
    return f"{val:.2f} PiB"
def sanitize_tunnel_name(name: str="NordWireConnect") -> str: return "NordWireConnect"
def ensure_system_only_dir(path: str):
    if System.is_reparse_point(path): raise ValueError(f"Refusing reparse point: {path}")
    os.makedirs(path, exist_ok=True)
    if System.is_reparse_point(path): raise ValueError(f"Refusing reparse point: {path}")
    if os.name == "nt":
        import win32security # type: ignore
        sd = win32security.ConvertStringSecurityDescriptorToSecurityDescriptor("D:P(A;OICI;FA;;;SY)(A;OICI;FA;;;BA)", win32security.SDDL_REVISION_1)
        dacl = sd.GetSecurityDescriptorDacl()
        win32security.SetNamedSecurityInfo(path, win32security.SE_FILE_OBJECT, win32security.DACL_SECURITY_INFORMATION | win32security.PROTECTED_DACL_SECURITY_INFORMATION, None, None, dacl, None)
def validate_base64_32(val: str) -> typing.Optional[str]:
    if not isinstance(val, str): return None
    s = val.strip()
    if "\r" in s or "\n" in s: return None
    try:
        if len(base64.b64decode(s, validate=True)) == 32: return s
    except Exception: pass
    return None
def sanitize_allowed_ips(raw_ips: str) -> typing.Optional[str]:
    if not isinstance(raw_ips, str) or "\r" in raw_ips or "\n" in raw_ips: return None
    valid = []
    for token_str in raw_ips.split(","):
        token = token_str.strip()
        if not token: continue
        try:
            net = ipaddress.ip_network(token, strict=False)
            valid.append(str(net))
        except Exception: return None
    return ", ".join(valid) if valid else None
def sanitize_nrpt_dns_servers(raw_dns: str) -> str:
    valid = []
    if isinstance(raw_dns, str) and raw_dns.strip():
        for token_str in re.split(r"[,;]", raw_dns):
            token = token_str.strip()
            if not token: continue
            try:
                ip_str = str(ipaddress.ip_address(token))
                if ip_str not in valid: valid.append(ip_str)
            except Exception: pass
    return ";".join(valid)
def build_validated_wireguard_conf(cfg: dict) -> tuple[str, dict]:
    if not isinstance(cfg, dict): raise ValueError("Missing tunnel configuration")
    private_key = validate_base64_32(cfg.get("private_key"))
    public_key = validate_base64_32(cfg.get("public_key"))
    if not private_key or not public_key: raise ValueError("Invalid WireGuard key")
    raw_psk = cfg.get("preshared_key")
    psk = None
    if raw_psk is not None:
        psk = validate_base64_32(raw_psk)
        if not psk: raise ValueError("Invalid WireGuard preshared key")
    raw_ep_ip = str(cfg.get("endpoint_ip") or "").strip()
    if "\r" in raw_ep_ip or "\n" in raw_ep_ip: raise ValueError("Invalid endpoint IP")
    ep_obj = ipaddress.ip_address(raw_ep_ip)
    if not ep_obj.is_global: raise ValueError("Endpoint IP must be a public address")
    ep_ip = str(ep_obj)
    raw_port = cfg.get("endpoint_port", 51820)
    if isinstance(raw_port, bool): raise ValueError("Invalid endpoint port")
    ep_port = int(raw_port)
    if not (1 <= ep_port <= 65535): raise ValueError("Invalid endpoint port")
    raw_mtu = cfg.get("mtu", 1420)
    if isinstance(raw_mtu, bool): raise ValueError("Invalid MTU")
    mtu_val = int(raw_mtu)
    if not (1280 <= mtu_val <= 1500): raise ValueError("Invalid MTU")
    dns_semi = sanitize_nrpt_dns_servers(cfg.get("dns") or "")
    dns_csv = ", ".join(dns_semi.split(";")) if dns_semi else "103.86.96.100, 103.86.99.100"
    allowed_ips = sanitize_allowed_ips(cfg.get("allowed_ips") or "")
    if not allowed_ips: raise ValueError("Invalid AllowedIPs")
    raw_ka = cfg.get("persistent_keepalive", 25)
    if isinstance(raw_ka, bool): raise ValueError("Invalid PersistentKeepalive")
    keepalive_val = int(raw_ka)
    if not (0 <= keepalive_val <= 65535): raise ValueError("Invalid PersistentKeepalive")
    raw_label = str(cfg.get("label") or "NordWireConnect").strip()
    label = re.sub(r"[^A-Za-z0-9._-]", "", raw_label)[:64] or "NordWireConnect"
    ep_fmt = f"[{ep_ip}]:{ep_port}" if ":" in ep_ip else f"{ep_ip}:{ep_port}"
    psk_line = f"\nPresharedKey = {psk}" if psk else ""
    conf_text = f"# {label}.conf\n[Interface]\nPrivateKey = {private_key}\nAddress = 10.5.0.2/16\nDNS = {dns_csv}\nMTU = {mtu_val}\n\n[Peer]\nPublicKey = {public_key}{psk_line}\nEndpoint = {ep_fmt}\nAllowedIPs = {allowed_ips}\nPersistentKeepalive = {keepalive_val}\n"
    return conf_text, {"dns": dns_csv, "mtu": mtu_val}
def write_secure_tunnel_conf(conf_text: str) -> str:
    ensure_system_only_dir(secure_tunnels_dir)
    tmp_path = secure_conf_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f: f.write(conf_text)
    os.replace(tmp_path, secure_conf_path)
    return secure_conf_path
def validate_pem_block(pem: str, begin_hdr: str, end_hdr: str, hex_only: bool=False) -> typing.Optional[str]:
    if not isinstance(pem, str) or len(pem) > 65536: return None
    lines = [ln.strip() for ln in pem.replace("\r", "").split("\n") if ln.strip()]
    if len(lines) < 3 or lines[0] != begin_hdr or lines[-1] != end_hdr: return None
    body_re = pem_hex_re if hex_only else pem_b64_re
    for ln in lines[1:-1]:
        if not body_re.match(ln): return None
    return "\n".join(lines)
def build_openvpn_bypass_routes(split_lan: bool=False, bypass_cidrs=None) -> list[str]:
    protected = (ipaddress.ip_network("10.5.0.0/16"), ipaddress.ip_network("103.86.96.0/22"), ipaddress.ip_network("103.86.99.0/24"))
    raw_list = []
    if split_lan:
        raw_list.extend([
            "10.0.0.0/14", "10.4.0.0/16", "10.6.0.0/15", "10.8.0.0/13",
            "10.16.0.0/12", "10.32.0.0/11", "10.64.0.0/10", "10.128.0.0/9",
            "172.16.0.0/12", "192.168.0.0/16", "169.254.0.0/16"
        ])
    for item in (bypass_cidrs or []):
        if str(item).strip(): raw_list.append(str(item).strip())
    nets = []
    for raw in raw_list:
        try: net = ipaddress.ip_network(raw, strict=False)
        except Exception: continue
        if net.version != 4 or net.prefixlen < 8: continue
        current = [net]
        for p in protected:
            next_nets = []
            for c in current:
                if c.overlaps(p):
                    inter = max(c.network_address, p.network_address)
                    mask = max(c.prefixlen, p.prefixlen)
                    next_nets.extend(list(c.address_exclude(ipaddress.ip_network(f"{inter}/{mask}"))))
                else: next_nets.append(c)
            current = next_nets
        nets.extend(current)
    if not nets: return []
    return [f"route {n.network_address} {n.netmask} net_gateway" for n in ipaddress.collapse_addresses(nets)]
def validate_openvpn_endpoints(cfg: dict) -> tuple[str, int, list[int]]:
    raw_ep_ip = str(cfg.get("endpoint_ip") or "").strip()
    if "\r" in raw_ep_ip or "\n" in raw_ep_ip: raise ValueError("Invalid endpoint IP")
    ep_obj = ipaddress.ip_address(raw_ep_ip)
    if not ep_obj.is_global: raise ValueError("Endpoint IP must be a public address")
    ep_ip = str(ep_obj)
    raw_port = cfg.get("endpoint_port", 1231)
    if isinstance(raw_port, bool): raise ValueError("Invalid endpoint port")
    ep_port = int(raw_port)
    if not (1 <= ep_port <= 65535): raise ValueError("Invalid endpoint port")
    raw_ports = cfg.get("endpoint_ports")
    ep_ports = []
    if isinstance(raw_ports, (list, tuple)) and raw_ports:
        for rp in raw_ports[:8]:
            if isinstance(rp, bool): raise ValueError("Invalid endpoint port")
            pv = int(rp)
            if not (1 <= pv <= 65535): raise ValueError("Invalid endpoint port")
            if pv not in ep_ports: ep_ports.append(pv)
    if not ep_ports: ep_ports = [ep_port]
    return ep_ip, ep_ports[0], ep_ports
def build_validated_openvpn_conf(cfg: dict, auth_path: str=None, status_path: str=None) -> tuple[str, str, dict]:
    if not isinstance(cfg, dict): raise ValueError("Missing OpenVPN configuration")
    ep_ip, ep_port, ep_ports = validate_openvpn_endpoints(cfg)
    ovpn_proto = str(cfg.get("ovpn_proto") or "tcp-client").strip().lower()
    if ovpn_proto not in ("tcp-client", "udp"): raise ValueError("Invalid OpenVPN protocol")
    hostname = str(cfg.get("hostname") or "").strip().lower().rstrip(".")
    if not ovpn_host_re.match(hostname): raise ValueError("Invalid NordVPN hostname")
    ovpn_user = cfg.get("ovpn_username")
    ovpn_pass = cfg.get("ovpn_password")
    if not isinstance(ovpn_user, str) or not isinstance(ovpn_pass, str): raise ValueError("Missing OpenVPN credentials")
    if not ovpn_user or not ovpn_pass or len(ovpn_user) > 256 or len(ovpn_pass) > 256: raise ValueError("Invalid OpenVPN credentials")
    if any(c in ovpn_user + ovpn_pass for c in "\r\n\x00"): raise ValueError("Invalid OpenVPN credentials")
    ca_pem = validate_pem_block(cfg.get("ca_pem"), "-----BEGIN CERTIFICATE-----", "-----END CERTIFICATE-----", hex_only=False)
    if not ca_pem: raise ValueError("Invalid CA certificate PEM")
    ta_pem = validate_pem_block(cfg.get("tls_auth_pem"), "-----BEGIN OpenVPN Static key V1-----", "-----END OpenVPN Static key V1-----", hex_only=True)
    if not ta_pem: raise ValueError("Invalid TLS-Auth static key PEM")
    dns_semi = sanitize_nrpt_dns_servers(cfg.get("dns") or "")
    dns_list = dns_semi.split(";") if dns_semi else ["103.86.96.100", "103.86.99.100"]
    dns_csv = ", ".join(dns_list)
    auth_file_path = str(auth_path or secure_ovpn_auth_path).replace("\\", "/")
    status_file_path = str(status_path or secure_ovpn_status_path).replace("\\", "/")
    if any(c in auth_file_path + status_file_path for c in '\r\n\x00"'): raise ValueError("Invalid OpenVPN runtime path")
    raw_label = str(cfg.get("label") or "NordWireConnect").strip()
    label = re.sub(r"[^A-Za-z0-9._-]", "", raw_label)[:64] or "NordWireConnect"
    routes = build_openvpn_bypass_routes(bool(cfg.get("split_lan", False)), cfg.get("bypass_cidrs"))
    dns_lines = "\n".join(f"dhcp-option DNS {d}" for d in dns_list)
    route_lines = ("\n" + "\n".join(routes)) if routes else ""
    remote_lines = "\n".join(f"remote {ep_ip} {p}" for p in ep_ports)
    conf_text = (
        f"# {label}.ovpn\n"
        f"client\n"
        f"dev tun\n"
        f"proto {ovpn_proto}\n"
        f"{remote_lines}\n"
        f"resolv-retry infinite\n"
        f"nobind\n"
        f"persist-key\n"
        f"persist-tun\n"
        f"remote-cert-tls server\n"
        f"verify-x509-name CN={hostname}\n"
        f"tls-client\n"
        f"tls-version-min 1.2\n"
        f"key-direction 1\n"
        f"auth SHA512\n"
        f"disable-dco\n"
        f"data-ciphers AES-256-GCM:AES-128-GCM:AES-256-CBC\n"
        f"data-ciphers-fallback AES-256-CBC\n"
        f"script-security 1\n"
        f"auth-retry nointeract\n"
        f"ping 15\n"
        f"ping-restart 0\n"
        f"ping-timer-rem\n"
        f"reneg-sec 0\n"
        f"connect-retry 1 2\n"
        f"connect-timeout 4\n"
        f"verb 3\n"
        f'pull-filter ignore "ifconfig-ipv6"\n'
        f'pull-filter ignore "route-ipv6"\n'
        f'pull-filter ignore "dhcp-option DNS"\n'
        f"{dns_lines}\n"
        f"block-outside-dns\n"
        f'auth-user-pass "{auth_file_path}"\n'
        f'status "{status_file_path}" 2\n'
        f"status-version 2"
        f"{route_lines}\n"
        f"<ca>\n{ca_pem}\n</ca>\n"
        f"<tls-auth>\n{ta_pem}\n</tls-auth>\n"
    )
    return conf_text, f"{ovpn_user}\n{ovpn_pass}\n", {"dns": dns_csv, "mtu": None, "protocol": "openvpn", "ovpn_proto": ovpn_proto, "port": ep_port, "ports": ep_ports}
def parse_openvpn_status(status_text: str) -> tuple[int, int]:
    tcp_rx, tcp_tx, tun_rx, tun_tx = None, None, 0, 0
    for ln in str(status_text or "").splitlines():
        if "," not in ln: continue
        key, val = ln.split(",", 1)
        val_s = val.strip()
        if not val_s.isdigit(): continue
        n = int(val_s)
        low_k = key.strip().lower()
        if low_k == "tcp/udp read bytes": tcp_rx = n
        elif low_k == "tcp/udp write bytes": tcp_tx = n
        elif low_k == "tun/tap read bytes": tun_rx = n
        elif low_k == "tun/tap write bytes": tun_tx = n
    rx = tcp_rx if tcp_rx is not None else tun_rx
    tx = tcp_tx if tcp_tx is not None else tun_tx
    return rx, tx
def secure_delete_file(path: str):
    if not path or System.is_reparse_point(path) or not os.path.isfile(path): return
    try:
        file_size = max(64, os.path.getsize(path))
        with open(path, "r+b") as wipe_file: wipe_file.write(b"\x00" * file_size)
    except Exception: pass
    try: os.remove(path)
    except Exception: pass
def read_active_tunnel_meta() -> dict:
    meta = {"dns": None, "mtu": None}
    if os.path.isfile(secure_conf_path):
        try:
            with open(secure_conf_path, "r", encoding="utf-8") as f:
                for ln in f:
                    low = ln.strip().lower()
                    if low.startswith("dns") and "=" in ln:
                        dns_semi = sanitize_nrpt_dns_servers(ln.split("=", 1)[1].strip())
                        if dns_semi: meta["dns"] = ", ".join(dns_semi.split(";"))
                    elif low.startswith("mtu") and "=" in ln:
                        raw_m = ln.split("=", 1)[1].strip()
                        if raw_m.isdigit() and 1280 <= int(raw_m) <= 1500: meta["mtu"] = int(raw_m)
        except Exception: pass
    return meta
