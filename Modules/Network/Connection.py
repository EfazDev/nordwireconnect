"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import time
import base64
import webbrowser
from Modules.Core import State, ServerCache, Account
from Modules.Network import Networking, Candidates
messagebox = State.messagebox
convert_to_channel = Candidates.convert_to_channel
is_openvpn_protocol = Candidates.is_openvpn_protocol
resolve_connection_protocols = Candidates.resolve_connection_protocols
target_is_obfuscated = Candidates.target_is_obfuscated

# Runtime
def differ_from_status_text() -> str:
    if is_vpn_paused(): return "Resume VPN Now"
    elif State.session_data.get("connected") == True: return "Disconnect from Server"
    elif (State.session_data.get("connection_text") or "").startswith("Connecting"): return "Cancel Connection"
    else: return "Connect to Server"
def differ_from_status_action():
    if is_vpn_paused():
        resume_paused_vpn()
        return
    if (State.session_data.get("connection_text") or "").startswith("Connecting"):
        State.mark_not_connected()
        State.reconnect_queued.clear()
        State.set_icon("app_icon.ico")
    elif State.session_data.get("connected") == True:
        s = disconnect()
        if s.get("suc") == True: State.successMessageBox("Successfully disconnected from NordVPN server!", "NordWireConnect")
    else:
        default_loc = State.config_data.get("default_location", "auto") or "auto"
        if default_loc == "auto" or "_" not in default_loc:
            State.config_data["server"] = "auto"
            State.addToThread(connect, (), connection=True)
        else:
            mode, server_loc = default_loc.split("_", 1)
            State.config_data["server"] = server_loc
            State.addToThread(connect, (mode,), connection=True)
def differ_from_status_action2(prev_protocol: str=None, prev_server_group: str=None):
    conn_txt = State.session_data.get("connection_text") or ""
    if State.reconnect_queued.is_set() or is_vpn_paused() or conn_txt.startswith("Connecting") or conn_txt.startswith("Not"): return
    State.reconnect_queued.set()
    def pre_connect():
        try: connect(exact_mode=State.session_data.get("exact_connect"), prev_protocol=prev_protocol, prev_server_group=prev_server_group)
        finally: State.reconnect_queued.clear()
    State.addToThread(pre_connect, (), connection=True)
def prompt_session_limit_guide():
    if State.tk_root:
        def ask_open():
            if messagebox.askyesno("Session Limit Reached", f"NordVPN rejected the handshake across multiple online servers.\n\nWait a moment before retrying (retrying immediately can extend NordVPN's cooldown), or close active sessions on other devices (max 10 simultaneous connections).\n\nOpen NordVPN's Session Limit help guide?", icon="warning"): webbrowser.open("https://support.nordvpn.com/hc/en-us/articles/47181405478417-I-get-the-Session-Limit-Reached-error-on-NordVPN")
        State.ui_queue.put(ask_open)
def is_vpn_paused() -> bool: return State.pause_until_monotonic > time.monotonic()
def pause_vpn(seconds: int, label: str=""):
    if not State.session_data.get("connected"): return
    State.paused_target = {"server": State.session_data.get("org_server_id") or State.config_data.get("server") or "auto", "exact_mode": State.session_data.get("exact_connect")}
    State.pause_until_monotonic = time.monotonic() + float(seconds)
    disconnect(only_disconnect=True)
    State.clear_pq_state()
    State.session_data.update({
        "session_time": 0, "connected": False, "server": None, "current_load": None,
        "server_health": "Good", "post_quantum": False, "pq_version": None,
        "download_data_usage": "0.00 B", "upload_data_usage": "0.00 B",
        "connection_text": f"Paused ({State.format_seconds(seconds)} left)",
    })
    State.session_data_modified()
    State.set_icon("warning.ico")
    State.update_tray()
    State.successMessageBox(f"Paused VPN for {label or State.format_seconds(seconds)}. Connection will resume automatically.", "VPN Paused")
def resume_paused_vpn():
    State.pause_until_monotonic = 0.0
    target = State.paused_target or {"server": State.config_data.get("server") or "auto", "exact_mode": None}
    State.paused_target = None
    State.config_data["server"] = target.get("server") or "auto"
    State.session_data["connection_text"] = "Connecting..."
    State.update_tray()
    State.addToThread(connect, (target.get("exact_mode"),), connection=True)
def cancel_pause_vpn():
    State.pause_until_monotonic = 0.0
    State.paused_target = None
    State.mark_not_connected()
    State.set_icon("app_icon.ico")
    State.successMessageBox("VPN pause canceled.", "NordWireConnect")
def connect_server(server_name: str, exact_mode: str=None):
    State.config_data["server"] = server_name
    try: connect(exact_mode=exact_mode)
    except Exception: pass
def connect_session():
    server = State.session_data.get("server")
    if State.session_data.get("connected") == True and State.config_data.get("auto_connect", True) == True and isinstance(server, dict):
        stats = State.send_command("tunnel-stats", timeout=5)
        adopted_proto = stats.get("protocol") or State.session_data.get("protocol") or "wireguard"
        can_adopt_pq = (adopted_proto == "openvpn") or (not State.session_data.get("post_quantum") and not State.check_post_quantum()) or State.active_pq_state.get("active") == True
        if stats.get("active") == True and can_adopt_pq and Networking.tunnel_check(timeout=2):
            State.session_data["protocol"] = adopted_proto
            State.mainMessage(f"Adopted active {'OpenVPN' if adopted_proto == 'openvpn' else 'WireGuard'} session on {server.get('name', 'Unknown')}!")
            State.connect_monotonic_time = time.monotonic() - float(State.session_data.get("session_time") or 0)
            State.last_tunnel_rx = int(stats.get("rx_bytes") or 0)
            State.last_tunnel_tx = int(stats.get("tx_bytes") or 0)
            State.last_physical_ips = Networking.get_physical_ipv4_set()
            State.session_data["server_health"] = Account.evaluate_server_health(server, stats.get("handshake_age"))
            State.session_data["download_data_usage"] = State.format_wireguard_bytes(State.last_tunnel_rx)
            State.session_data["upload_data_usage"] = State.format_wireguard_bytes(State.last_tunnel_tx)
            State.send_command("set-nrpt-dns-lock", {"enabled": State.check_routing_leak_protection(), "dns_servers": Networking.get_active_conf_dns()}, timeout=8)
            State.send_command("set-ipv6-instant-reject", {"enabled": State.check_instant_reject_ipv6(), "split_lan": State.check_split_lan_routing(), "reject_ipv6_cidrs": Networking.compute_instant_reject_ipv6_cidrs()}, timeout=8)
            if adopted_proto != "openvpn":
                if State.config_data.get("mtu") is None: State.addToThread(Networking.clamp_tunnel_path_mtu, (Networking.get_active_conf_mtu(),))
                elif isinstance(State.config_data.get("mtu"), int): State.active_tunnel_mtu = State.config_data["mtu"]
            State.set_icon("connected.ico")
            State.update_tray()
            return
        State.mainMessage("Restoring previous session...")
        org = State.session_data.get("org_server_id") or "auto"
        org_exact_connect = State.session_data.get("exact_connect")
        prev_server_short = (server.get("name") or "").replace(" ", "").replace("#", "")
        if prev_server_short: connect_server(prev_server_short, exact_mode="server")
        State.config_data["server"] = org
        State.session_data["exact_connect"] = org_exact_connect
        if State.session_data.get("connected"):
            State.session_data["org_server_id"] = org
            State.session_data_modified()
        elif org:
            State.mainMessage("Previous node unavailable; falling back to saved location preference..")
            State.config_data["server"] = org
            connect(exact_mode=org_exact_connect)
    elif (State.session_data.get("connection_text") or "").startswith("Connecting"):
        State.mainMessage("Reconnecting..")
        State.session_data.update({"connected": False, "connection_text": "Not Connected", "server": None, "current_load": None, "exact_connect": None})
        State.config_data["server"] = None
        differ_from_status_action()
    elif State.send_command("connection-status", timeout=5).get("active") == True: disconnect()
def fetch_server_recommendations(url: str, timeout: float=10.0):
    return Candidates.fetch_server_recommendations(url, timeout=timeout, disconnect_func=disconnect)
def verify_new_tunnel(timeout: float=7.0) -> tuple[bool, dict]:
    deadline = time.monotonic() + timeout
    Networking.tunnel_check(timeout=1.5)
    last_trigger = time.monotonic()
    while time.monotonic() < deadline:
        if State.session_data["connection_text"] == "Not Connected" and State.session_data["connected"] == False: return False, {}
        stats = State.send_command("tunnel-stats", timeout=5)
        if stats.get("has_handshake") == True and Networking.tunnel_check(timeout=2.0): return True, stats
        time.sleep(0.25)
        if (time.monotonic() - last_trigger) >= 1.0:
            Networking.tunnel_check(timeout=1.0)
            last_trigger = time.monotonic()
    stats = State.send_command("tunnel-stats", timeout=5)
    if stats.get("has_handshake") == True and Networking.tunnel_check(timeout=2.5): return True, stats
    return False, stats
def abort_connect(snap: dict, tunnel_touched: bool, keep_existing: bool=False):
    if keep_existing and snap["prev_connected"] and not tunnel_touched:
        current_stats = State.send_command("tunnel-stats", timeout=4)
        if isinstance(current_stats, dict) and current_stats.get("active") == True:
            State.session_data.update(snap["prev_session"])
            State.active_pq_state.update(snap["prev_pq_state"])
            cfg_reverted = False
            if snap["prev_protocol"] and State.config_data.get("protocol") != snap["prev_protocol"]:
                State.config_data["protocol"] = snap["prev_protocol"]
                cfg_reverted = True
            if snap["prev_server_group"] and State.config_data.get("server_group") != snap["prev_server_group"]:
                State.config_data["server_group"] = snap["prev_server_group"]
                cfg_reverted = True
            if cfg_reverted: State.save_configuration(quiet=True)
            State.session_data_modified()
            State.set_icon(snap["prev_icon"] or "connected.ico")
            State.update_tray()
            State.mainMessage(f"Kept existing connection on {snap['prev_session']['server'].get('name', 'NordVPN')}.")
            return
    status_check = None if (snap["prev_connected"] or tunnel_touched) else State.send_command("connection-status", timeout=3)
    if snap["prev_connected"] or tunnel_touched or (isinstance(status_check, dict) and status_check.get("active") == True):
        disconnect(only_disconnect=True)
    State.mark_not_connected()
    State.set_icon("error.ico")
def ensure_credentials_and_connectivity(protocol_plan: list, snap: dict, state_flags: dict) -> tuple[list, bool]:
    if not State.private_key and State.config_data.get("encrypted_private_key"):
        try: State.private_key = State.decode_data("private_key", State.config_data["encrypted_private_key"])
        except Exception: State.private_key = None
    if not State.private_key and State.config_data.get("access_token"):
        try: Account.fetch_and_cache_credentials(State.decode_data("access_token", State.config_data["access_token"]))
        except Exception: pass
    has_ovpn_in_plan = any(is_openvpn_protocol(p) for p in protocol_plan)
    ovpn_user, ovpn_pass = Account.get_openvpn_credentials() if has_ovpn_in_plan else ("", "")
    if "wireguard" in protocol_plan and not State.private_key:
        if has_ovpn_in_plan and ovpn_user and ovpn_pass: protocol_plan = [p for p in protocol_plan if is_openvpn_protocol(p)]
        else:
            State.errorMessage("Please provide your Access Token before trying to connect!")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
            return protocol_plan, False
    if all(is_openvpn_protocol(p) for p in protocol_plan) and not (ovpn_user and ovpn_pass):
        State.errorMessage("Please provide your Access Token before trying to connect!")
        abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
        return protocol_plan, False
    if not Networking.tunnel_check(timeout=2.5):
        state_flags["tunnel_touched"] = True
        disconnect(only_disconnect=True)
        time.sleep(0.5)
    if not Networking.tunnel_check(timeout=2.5):
        if State.config_data.get("auto_connect", True) == True:
            State.errorMessage("There was an issue trying to connect to your internet. Press Cancel Connection if you want to disconnect.")
            State.set_icon("warning.ico")
            while not Networking.tunnel_check(timeout=1.5):
                if State.session_data["connection_text"] == "Not Connected" and State.session_data["connected"] == False: break
                time.sleep(1)
            if State.session_data["connection_text"] == "Not Connected" and State.session_data["connected"] == False:
                if snap["prev_connected"] or state_flags["tunnel_touched"]: disconnect(only_disconnect=True)
                State.mainMessage("Canceled connection.")
                return protocol_plan, False
            State.set_icon("awaiting.ico")
        else:
            State.errorMessage("There was an issue trying to connect to your internet.")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
            return protocol_plan, False
    cached_plan = State.config_data.get("plan_renewal_data")
    if isinstance(cached_plan, dict) and cached_plan.get("expiry"):
        cached_exp_dt = State.convert_nordtime_to_datetime(cached_plan["expiry"])
        if cached_exp_dt and cached_exp_dt <= State.get_current_time():
            ens_state, ens_msg = Account.verify_account_ens_state()
            if ens_state == "unauthenticated":
                State.errorMessage(ens_msg, "Access Token Revoked")
                abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
                return protocol_plan, False
            elif ens_state == "expired":
                State.errorMessage(ens_msg, "NordVPN Plan Expired")
                abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
                return protocol_plan, False
    return protocol_plan, True
def resolve_specific_server_plan(exact_mode: str, configured_proto: str, protocol_plan: list, is_obfuscated: bool, snap: dict, state_flags: dict) -> tuple[list, bool, list, bool]:
    if exact_mode != "server": return protocol_plan, is_obfuscated, None, True
    preloaded_specific, spec_err = Candidates.lookup_specific_server_candidates(disconnect_func=disconnect)
    if spec_err:
        State.errorMessage(spec_err)
        abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
        return protocol_plan, is_obfuscated, None, False
    spec_srv = preloaded_specific[0]
    if ServerCache.server_is_obfuscated(spec_srv): is_obfuscated = True
    if configured_proto in ("openvpn_tcp", "openvpn_udp"):
        if not ServerCache.server_supports_protocol(spec_srv, configured_proto):
            State.errorMessage(f"Selected server does not support {'OpenVPN (TCP)' if configured_proto == 'openvpn_tcp' else 'OpenVPN (UDP)'}.")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
            return protocol_plan, is_obfuscated, preloaded_specific, False
        protocol_plan = [configured_proto]
    elif ServerCache.server_is_obfuscated(spec_srv) or (not ServerCache.get_wireguard_public_key(spec_srv) and ServerCache.server_supports_openvpn(spec_srv)):
        protocol_plan = ["openvpn"]
        ovpn_user, ovpn_pass = Account.get_openvpn_credentials()
        if not (ovpn_user and ovpn_pass):
            State.errorMessage("Please provide your Access Token before trying to connect!")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
            return protocol_plan, is_obfuscated, preloaded_specific, False
        if configured_proto != "openvpn": State.mainMessage("Selected server requires OpenVPN; switching to OpenVPN.")
    return protocol_plan, is_obfuscated, preloaded_specific, True
def ensure_protocol_binaries(protocol_plan: list, snap: dict, state_flags: dict) -> tuple[list, bool]:
    if "wireguard" in protocol_plan and not State.system_class.get_current_wireguard_version():
        if any(is_openvpn_protocol(p) for p in protocol_plan) and Account.get_current_openvpn_version(): protocol_plan = [p for p in protocol_plan if is_openvpn_protocol(p)]
        else:
            State.successMessageBox("Wireguard was not found in your computer. Installing now.", "NordWireConnect")
            if not State.system_class.install_wireguard(State.send_command):
                State.errorMessage("Failed to install WireGuard.")
                abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
                return protocol_plan, False
    if all(is_openvpn_protocol(p) for p in protocol_plan) and not Account.get_current_openvpn_version():
        if State.ask_yes_no_sync("Install OpenVPN?", "OpenVPN is required for this server or protocol and is not installed yet.\nDo you want to download and install OpenVPN now?"):
            if not State.system_class.install_openvpn(State.send_command):
                State.errorMessage("Failed to install OpenVPN.")
                abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
                return protocol_plan, False
        else:
            State.errorMessage("OpenVPN is required for this server or protocol. Install it from 'Check for Protocol Updates' in the tray menu.")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=True)
            return protocol_plan, False
    return protocol_plan, True
def get_connect_network_info(active_group_key: str, state_flags: dict) -> dict:
    Networking.refresh_user_insights(force=False)
    Networking.prune_excluded_hosts()
    target_server_cfg = State.config_data.get("server")
    if State.config_data.get("allowlisted_domains"):
        domain_ips = Networking.resolve_allowlisted_domains(force=True)
        if domain_ips: State.mainMessage(f"Resolved {len(domain_ips)} bypass IP(s) for allowlisted domains.")
    effective_subnets = Networking.get_effective_allowlisted_subnets(force_resolve=False)
    nrpt_enabled = State.check_routing_leak_protection()
    reject_v6_enabled = State.check_instant_reject_ipv6()
    split_lan_enabled = State.check_split_lan_routing()
    return {
        "group_filter": ServerCache.get_group_query_filter(active_group_key),
        "coord_query": Networking.get_coordinates_query(),
        "target_server_cfg": target_server_cfg,
        "target_norm": target_server_cfg.replace(" ", "").replace("#", "") if isinstance(target_server_cfg, str) else "",
        "allowed_ips_str": Networking.compute_allowed_ips(split_lan_enabled, nrpt_enabled, effective_subnets),
        "bypass_cidrs": list(effective_subnets),
        "nrpt_enabled": nrpt_enabled,
        "reject_v6_enabled": reject_v6_enabled,
        "split_lan_enabled": split_lan_enabled,
        "reject_v6_cidrs": Networking.build_reject_ipv6_cidrs(split_lan_enabled, effective_subnets),
        "dns": Networking.resolve_tunnel_dns(),
        "mtu": Networking.resolve_nordlynx_mtu(),
        "keepalive_val": State.config_data.get("persistent_keepalive", 25),
        "tunnel_touched": state_flags["tunnel_touched"],
    }
def finalize_connection(connected_server: dict, connected_stats: dict, connected_pq_res, connected_wg_pub: str, connected_protocol: str, connected_transport: str, connected_mtu_val: int, exact_mode: str):
    if connected_protocol != "openvpn" and State.config_data.get("mtu") is None:
        State.active_tunnel_mtu = connected_mtu_val
        State.addToThread(Networking.clamp_tunnel_path_mtu, (connected_mtu_val,))
    State.connect_monotonic_time = time.monotonic()
    if connected_protocol != "openvpn" and connected_pq_res:
        State.active_pq_state.update({
            "active": True,
            "pq_secret": connected_pq_res["pq_secret"],
            "wg_secret": connected_pq_res["wg_secret"],
            "wg_public": connected_pq_res["wg_public"],
            "server_public": base64.b64decode(connected_wg_pub),
            "server_public_b64": connected_wg_pub,
            "pq_shared": connected_pq_res["pq_shared"],
            "version": connected_pq_res["version"],
            "last_rekey": State.connect_monotonic_time,
            "last_ok_rekey": State.connect_monotonic_time,
            "fail_count": 0,
            "rekeyed_handshake_ts": None,
            "rekey_retry_after": 0.0,
            "rekeyed_in_cycle": False
        })
        State.session_data["post_quantum"] = True
        State.session_data["pq_version"] = connected_pq_res["version"]
    else:
        State.clear_pq_state()
        State.session_data["post_quantum"] = False
        State.session_data["pq_version"] = None
    State.session_data["protocol"] = connected_protocol or "wireguard"
    State.session_data["protocol_transport"] = connected_transport
    State.last_tunnel_rx = int(connected_stats.get("rx_bytes", 0))
    State.last_tunnel_tx = int(connected_stats.get("tx_bytes", 0))
    State.last_physical_ips = Networking.get_physical_ipv4_set()
    conn_country, conn_city = ServerCache.get_server_location(connected_server)
    State.successMessage(f"Successfully connected to server: {connected_server['name']}!")
    if State.session_data["protocol"] == "openvpn": State.successMessage(f"Protocol: OpenVPN ({connected_transport or 'TCP'})")
    elif connected_pq_res: State.successMessage(f"Encryption: Post-Quantum (Kyber768 v{connected_pq_res['version']})")
    State.successMessage(f"Load: {connected_server['load']}%")
    State.successMessage(f"City: {conn_city or 'N/A'}")
    State.successMessage(f"IP Address: {connected_server['station']}")
    State.successMessage(f"Hostname: {connected_server['hostname']}")
    State.session_data.update({
        "connected": True,
        "server": connected_server,
        "current_load": connected_server["load"],
        "server_health": Account.evaluate_server_health(connected_server, connected_stats.get("handshake_age")),
        "connection_text": f"Connected to {connected_server['name']}",
        "session_time": 0,
        "download_data_usage": State.format_wireguard_bytes(State.last_tunnel_rx),
        "upload_data_usage": State.format_wireguard_bytes(State.last_tunnel_tx),
        "exact_connect": exact_mode,
        "org_server_id": State.config_data["server"],
    })
    State.session_data_modified()
    ServerCache.add_server_to_history({
        "city": conn_city or "N/A",
        "country": conn_country or "N/A",
        "time": State.get_current_time().timestamp(),
        "name": connected_server["name"],
    })
    State.successMessageBox(f"Successfully connected to server: {connected_server['name']}!", "Yay!")
    State.set_icon("connected.ico")
def connect(exact_mode: str=None, prev_protocol: str=None, prev_server_group: str=None):
    State.needing_state()
    prev_connected = State.session_data.get("connected") == True and isinstance(State.session_data.get("server"), dict)
    snap = {
        "prev_connected": prev_connected,
        "prev_session": dict(State.session_data) if prev_connected else None,
        "prev_pq_state": dict(State.active_pq_state) if prev_connected else None,
        "prev_icon": State.current_icon_name,
        "prev_protocol": prev_protocol,
        "prev_server_group": prev_server_group,
    }
    state_flags = {"tunnel_touched": False}
    try:
        State.clear_pq_state()
        State.pause_until_monotonic = 0.0
        State.paused_target = None
        State.session_data.update({
            "session_time": 0, "connected": False, "server_health": "Good",
            "post_quantum": False, "pq_version": None, "protocol": None,
            "protocol_transport": None, "connection_text": "Connecting...",
        })
        State.session_data_modified()
        State.set_icon("awaiting.ico")

        active_group_key = State.config_data.get("server_group") or "all"
        active_group_id = State.nord_server_groups.get(active_group_key, (None, None))[1]
        is_obfuscated = target_is_obfuscated(exact_mode, State.config_data.get("server"), active_group_key)
        configured_proto = (State.config_data.get("protocol") or "auto").lower()
        protocol_plan = resolve_connection_protocols(configured_proto, is_obfuscated)

        protocol_plan, ok = ensure_credentials_and_connectivity(protocol_plan, snap, state_flags)
        if not ok: return
        protocol_plan, is_obfuscated, preloaded_specific, ok = resolve_specific_server_plan(exact_mode, configured_proto, protocol_plan, is_obfuscated, snap, state_flags)
        if not ok: return
        protocol_plan, ok = ensure_protocol_binaries(protocol_plan, snap, state_flags)
        if not ok: return

        connect_info = get_connect_network_info(active_group_key, state_flags)
        connected_server, connected_stats, connected_pq_res, connected_wg_pub, connected_protocol, connected_transport = None, {}, None, "", None, None
        pq_failures, attempts, last_err_msg, checked_account_ens = 0, 0, None, False

        for idx_p, current_protocol in enumerate(protocol_plan):
            if is_openvpn_protocol(current_protocol) and idx_p > 0 and not Account.get_current_openvpn_version():
                State.mainMessage("WireGuard connection failed; install OpenVPN from 'Check for Protocol Updates' to enable automatic OpenVPN fallback.")
                continue
            if idx_p > 0 and is_openvpn_protocol(current_protocol): State.warnMessage("WireGuard connection failed; falling back to OpenVPN..")
            all_servers, fetch_err, sel_group_id, group_country_norm, asn_city_name = Candidates.fetch_protocol_candidates(
                current_protocol, exact_mode, active_group_key, active_group_id, connect_info["group_filter"], connect_info["coord_query"], is_obfuscated, preloaded_specific=preloaded_specific, disconnect_func=disconnect
            )
            if fetch_err:
                last_err_msg = fetch_err
                continue
            State.mainMessage(f"Loaded {len(all_servers)} NordVPN server recommendation(s).")
            asn_city_norm = asn_city_name.replace(" ", "") if isinstance(asn_city_name, str) else None
            State.mainMessage(f"Connecting to NordVPN Servers in {connect_info['target_server_cfg']}..")
            connect_info["tunnel_touched"] = state_flags["tunnel_touched"]
            if current_protocol == "wireguard":
                res = Candidates.connect_wireguard_candidates(all_servers, exact_mode, sel_group_id, group_country_norm, asn_city_norm, connect_info, 8, checked_account_ens, verify_func=verify_new_tunnel, disconnect_func=disconnect)
                pq_failures = res["pq_failures"]
            elif is_openvpn_protocol(current_protocol):
                res = Candidates.connect_openvpn_candidates(current_protocol, all_servers, exact_mode, sel_group_id, group_country_norm, asn_city_norm, connect_info, 8, checked_account_ens, verify_func=verify_new_tunnel, disconnect_func=disconnect)
                if res.get("err"): last_err_msg = res["err"]
            else: continue
            state_flags["tunnel_touched"] = state_flags["tunnel_touched"] or res["tunnel_touched"]
            checked_account_ens = res["checked_ens"]
            attempts = res["attempts"]
            if res["abort"]:
                State.errorMessage(res["abort"][0], res["abort"][1])
                if res.get("prompt_session_limit"): prompt_session_limit_guide()
                abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
                return
            if res["server"]:
                connected_server = res["server"]
                connected_stats = res["stats"]
                connected_protocol = "openvpn" if is_openvpn_protocol(current_protocol) else "wireguard"
                connected_transport = res["transport"]
                connected_pq_res = res.get("pq_res")
                connected_wg_pub = res.get("wg_pub", "")
            if connected_server or (State.session_data.get("connection_text") == "Not Connected" and State.session_data.get("connected") == False): break

        if State.session_data["connection_text"] == "Not Connected" and State.session_data["connected"] == False:
            if connected_server or prev_connected or state_flags["tunnel_touched"]: disconnect(only_disconnect=True)
            return
        elif connected_server:
            finalize_connection(connected_server, connected_stats, connected_pq_res, connected_wg_pub, connected_protocol, connected_transport, connect_info["mtu"], exact_mode)
        else:
            if pq_failures > 0 and pq_failures == attempts and protocol_plan == ["wireguard"]: State.errorMessage("Unable to complete Post-Quantum handshake. You can disable Post-Quantum Encryption in Configuration > Connection.")
            elif last_err_msg: State.errorMessage(last_err_msg)
            else: State.errorMessage("Unable to connect to a NordVPN server.")
            abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
            return
    except Exception as e:
        State.errorMessage(f"Unable to connect to a NordVPN server due to an error: {State.trace(e)}.")
        abort_connect(snap, state_flags["tunnel_touched"], keep_existing=False)
        return
    finally: State.unneeding_state()
def disconnect(only_disconnect: bool=False) -> dict:
    State.mainMessage("Disconnecting OpenVPN.." if State.session_data.get("protocol") == "openvpn" else "Disconnecting Wireguard..")
    State.clear_pq_state()
    State.last_tunnel_rx = 0
    State.last_tunnel_tx = 0
    if only_disconnect == False:
        State.pause_until_monotonic = 0.0
        State.paused_target = None
        State.reconnect_queued.clear()
        State.session_data.update({
            "session_time": 0, "connection_text": "Not Connected", "connected": False,
            "server": None, "current_load": None, "server_health": "Good",
            "post_quantum": False, "pq_version": None, "protocol": None,
            "protocol_transport": None, "download_data_usage": "0.00 B", "upload_data_usage": "0.00 B",
        })
        State.session_data_modified()
        if State.add_data_count > 0:
            State.add_data_count = 0
            State.save_configuration(quiet=True)
        State.set_icon("app_icon.ico")
        State.update_tray()
    return State.send_command("combined-disconnect", timeout=30)
def brute_end_wireguard():
    disconnect()
    State.mark_not_connected()
