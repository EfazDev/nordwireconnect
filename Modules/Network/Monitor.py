"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import time
import base64
from Modules.Core import State, ServerCache, Account
from Modules.Network import Networking, PostQuantum, Connection

# Variables
last_tray_title = None

# Runtime
def update_ui_timer():
    global last_tray_title
    try:
        server = State.session_data.get("server")
        if State.session_data.get("connected") == True and isinstance(server, dict):
            if State.connect_monotonic_time > 0: State.session_data["session_time"] = max(0, int(time.monotonic() - State.connect_monotonic_time))
            server_name = server.get("name") or "Unknown"
            city_name = ServerCache.get_server_location(server)[1] or "N/A"
            session_seconds = State.session_data.get("session_time") or 0
            title_seconds = (session_seconds // 5) * 5
            new_title = f"NordWireConnect v{State.version}\nConnected to {server_name}!\nCity: {city_name}\nSession Time: {State.format_seconds(title_seconds)}"
            if State.pystray_icon and new_title != last_tray_title: last_tray_title = new_title; State.pystray_icon.title = new_title
            sig = (True, server_name, State.session_data.get("current_load"), State.session_data.get("server_health"), State.session_data.get("download_data_usage"), State.session_data.get("upload_data_usage"), session_seconds // 15)
            if sig != State.last_tray_signature:
                State.last_tray_signature = sig
                State.update_tray()
        elif State.pause_until_monotonic > 0:
            rem = int(round(State.pause_until_monotonic - time.monotonic()))
            if rem <= 0: Connection.resume_paused_vpn()
            else:
                rem_txt = State.format_seconds(rem)
                State.session_data["connection_text"] = f"Paused ({rem_txt} left)"
                new_title = f"NordWireConnect v{State.version}\nVPN Paused ({rem_txt} left)"
                if State.pystray_icon and new_title != last_tray_title: last_tray_title = new_title; State.pystray_icon.title = new_title
                sig = ("paused", rem // 5)
                if sig != State.last_tray_signature:
                    State.last_tray_signature = sig
                    State.update_tray()
        else:
            new_title = f"NordWireConnect v{State.version}"
            if State.pystray_icon and new_title != last_tray_title: last_tray_title = new_title; State.pystray_icon.title = new_title
            sig = (False, State.session_data.get("connection_text"))
            if sig != State.last_tray_signature:
                State.last_tray_signature = sig
                State.update_tray()
    except Exception: pass
    if not State.stop_app: State.tk_root.after(1000, update_ui_timer)
def should_trigger_pq_rekey(pq_state: dict, stats: dict, now: float) -> bool:
    if now < float(pq_state.get("rekey_retry_after") or 0.0): return False
    hs_age = stats.get("handshake_age")
    latest_hs = int(stats.get("latest_handshake") or 0)
    if latest_hs > 0:
        if pq_state.get("rekeyed_handshake_ts") == latest_hs: return False
        if pq_state.get("rekeyed_handshake_ts") not in (None, latest_hs):
            pq_state["last_ok_rekey"] = now
            pq_state["fail_count"] = 0
            pq_state["rekeyed_in_cycle"] = False
        return hs_age is not None and hs_age >= 75.0
    if hs_age is not None:
        if hs_age < 60.0:
            pq_state["rekeyed_in_cycle"] = False
            return False
        if pq_state.get("rekeyed_in_cycle"): return False
        return hs_age >= 75.0
    return (now - float(pq_state.get("last_rekey") or 0.0)) >= 105.0
def update_monitor_usage(stats: dict):
    if not stats.get("service_running"): return
    rx_now = int(stats.get("rx_bytes") or 0)
    tx_now = int(stats.get("tx_bytes") or 0)
    delta_rx = (rx_now - State.last_tunnel_rx) if rx_now >= State.last_tunnel_rx else rx_now
    delta_tx = (tx_now - State.last_tunnel_tx) if tx_now >= State.last_tunnel_tx else tx_now
    State.last_tunnel_rx = rx_now
    State.last_tunnel_tx = tx_now
    if delta_rx > 0 or delta_tx > 0: Account.add_data_usage_to_history(delta_rx, delta_tx)
    State.session_data["download_data_usage"] = State.format_wireguard_bytes(rx_now)
    State.session_data["upload_data_usage"] = State.format_wireguard_bytes(tx_now)
def handle_network_change(is_ovpn_session: bool, in_connect_grace: bool) -> bool:
    current_ips = Networking.get_physical_ipv4_set()
    if not current_ips or current_ips == State.last_physical_ips: return False
    prev_ips = State.last_physical_ips
    State.last_physical_ips = current_ips
    if not prev_ips or in_connect_grace: return False
    State.mainMessage(f"Physical network change detected ({sorted(current_ips)}); checking VPN tunnel..")
    if is_ovpn_session:
        if not Networking.tunnel_check(timeout=1.8):
            State.warnMessage("Rebinding VPN tunnel after network change..")
            Connection.differ_from_status_action2()
            return True
        return False
    prev_mtu = State.active_tunnel_mtu
    target_mtu = Networking.resolve_nordlynx_mtu(force_gw=True)
    conf_mtu = Networking.get_active_conf_mtu()
    mtu_shrunk = State.config_data.get("mtu") is None and prev_mtu is not None and target_mtu < prev_mtu
    if mtu_shrunk or not Networking.tunnel_check(timeout=1.8):
        State.warnMessage("Rebinding VPN tunnel after network change..")
        Connection.differ_from_status_action2()
        return True
    elif State.config_data.get("mtu") is None:
        probe_ceil = min(target_mtu, conf_mtu)
        if prev_mtu is not None and probe_ceil > prev_mtu: State.send_command("set-tunnel-mtu", {"mtu": probe_ceil}, timeout=8)
        Networking.clamp_tunnel_path_mtu(probe_ceil)
    return False
def handle_pq_rekey(stats: dict, is_ovpn_session: bool) -> bool:
    if is_ovpn_session or not State.active_pq_state.get("active") or State.reconnect_queued.is_set(): return False
    now_pq = time.monotonic()
    if not should_trigger_pq_rekey(State.active_pq_state, stats, now_pq): return False
    try:
        new_psk = PostQuantum.rekey(
            State.active_pq_state["pq_secret"],
            State.active_pq_state["version"],
            pre_shared_key=State.active_pq_state["pq_shared"],
            wg_client_public=State.active_pq_state["wg_public"],
            wg_server_public=State.active_pq_state["server_public"],
            timeout=5.0
        )
        new_psk_b64 = base64.b64encode(new_psk).decode("ascii")
        if State.send_command("set-tunnel-psk", {"public_key": State.active_pq_state["server_public_b64"], "preshared_key": new_psk_b64}, timeout=10).get("suc") == True:
            State.active_pq_state.update({"pq_shared": new_psk, "last_rekey": now_pq, "last_ok_rekey": now_pq, "fail_count": 0, "rekey_retry_after": 0.0, "rekeyed_in_cycle": True})
            if int(stats.get("latest_handshake") or 0) > 0: State.active_pq_state["rekeyed_handshake_ts"] = int(stats.get("latest_handshake"))
            State.mainMessage("Rotated Post-Quantum preshared key.")
        else: raise RuntimeError("Service failed to apply rotated PSK")
    except Exception as pq_rekey_err:
        State.active_pq_state["fail_count"] += 1
        State.active_pq_state["rekey_retry_after"] = now_pq + 5.0
        State.warnMessage(f"Post-Quantum rekey failed ({State.active_pq_state['fail_count']}): {pq_rekey_err}")
        err_code = getattr(pq_rekey_err, "status_code", None)
        hs_now = stats.get("handshake_age")
        if err_code in (3, 5, 8) or State.active_pq_state["fail_count"] >= 2 or (hs_now is not None and hs_now >= 155.0):
            current_pq_server = State.session_data.get("server")
            if err_code in (1, 2, 3, 5, 7) and State.session_data.get("exact_connect") != "server" and isinstance(current_pq_server, dict) and current_pq_server.get("id"): State.last_swapped_server_id = current_pq_server["id"]
            State.warnMessage("Refreshing Post-Quantum session after rekey failure..")
            Connection.differ_from_status_action2()
            return True
    return False
def check_loss_protection(stats: dict, is_ovpn_session: bool, in_connect_grace: bool, in_resume_grace: bool, tick: int) -> bool:
    if not State.config_data.get("loss_connect_protection", True) or in_connect_grace or in_resume_grace: return False
    if stats.get("service_running") == False:
        State.warnMessage("OpenVPN tunnel stopped unexpectedly; reconnecting.." if is_ovpn_session else "WireGuard tunnel service stopped unexpectedly; reconnecting..")
        Connection.differ_from_status_action2()
        return True
    if stats.get("active") == False:
        Networking.tunnel_check(timeout=2.0)
        time.sleep(2.0)
        recheck = State.send_command("tunnel-stats", timeout=8)
        if recheck.get("suc") == True and recheck.get("active") == False and not Networking.tunnel_check(timeout=3.0):
            State.warnMessage("OpenVPN tunnel unresponsive; reconnecting.." if is_ovpn_session else "WireGuard handshake expired and tunnel unresponsive; reconnecting..")
            Connection.differ_from_status_action2()
            return True
    if tick % 6 == 0 and not Networking.tunnel_check(timeout=2.5):
        time.sleep(2.5)
        if not Networking.tunnel_check(timeout=3.0) and not (State.session_data.get("connection_text") or "").startswith("Connecting"):
            State.warnMessage("End-to-end connectivity lost; reconnecting..")
            Connection.differ_from_status_action2()
            return True
    return False
def check_server_health(current_server: dict, is_ovpn_session: bool, hs_age) -> bool:
    if not isinstance(current_server, dict) or not current_server.get("id"): return False
    server_id = current_server["id"]
    servers_resp = State.requests.get(f"https://api.nordvpn.com/v1/servers?{State.server_filter}&filters[servers.id]={server_id}&limit=1", timeout=8)
    if servers_resp.ok and isinstance(servers_resp.json, list):
        matched_srv = next((srv for srv in servers_resp.json if isinstance(srv, dict) and srv.get("id") == server_id), None)
        ovpn_chk_proto = "openvpn"
        if is_ovpn_session:
            tr_upper = str(State.session_data.get("protocol_transport") or "").upper()
            if tr_upper.startswith("TCP"): ovpn_chk_proto = "openvpn_tcp"
            elif tr_upper.startswith("UDP"): ovpn_chk_proto = "openvpn_udp"
        if matched_srv is None or matched_srv.get("status") != "online" or not ServerCache.server_supports_protocol(matched_srv, ovpn_chk_proto if is_ovpn_session else "wireguard"):
            State.session_data["server_health"] = "Maintenance"
            if State.check_server_health_monitor():
                Networking.exclude_maintenance_host(current_server.get("hostname", ""))
                State.last_swapped_server_id = server_id
                if State.session_data.get("exact_connect") == "server":
                    c_country, c_city = ServerCache.get_server_location(current_server)
                    if c_city and c_city != c_country:
                        State.config_data["server"] = c_city
                        State.session_data["exact_connect"] = "city"
                    elif c_country:
                        State.config_data["server"] = c_country
                        State.session_data["exact_connect"] = "country"
                    else:
                        State.config_data["server"] = "auto"
                        State.session_data["exact_connect"] = None
                State.warnMessage(f"Server {current_server.get('name')} entered maintenance; migrating to a healthy server..")
                State.notification("Server Maintenance", f"{current_server.get('name')} entered maintenance. Reconnecting to a healthy server..")
                Connection.differ_from_status_action2()
                return True
        else:
            State.session_data["current_load"] = matched_srv.get("load", State.session_data.get("current_load"))
            State.session_data["server_health"] = Account.evaluate_server_health(matched_srv, hs_age)
    threshold = State.config_data.get("load_swapping_threshold", 50)
    if State.check_load_swapping() and State.session_data.get("exact_connect") != "server" and isinstance(State.session_data.get("current_load"), (int, float)) and State.session_data["current_load"] >= threshold:
        State.mainMessage(f"Server load ({State.session_data['current_load']}%) >= {threshold}%; swapping to lower-load server..")
        State.last_swapped_server_id = server_id
        Connection.differ_from_status_action2()
    return False
def connection_monitor_loop():
    tick = 0
    while not State.stop_app:
        time.sleep(5)
        if State.stop_app: break
        tick += 1
        try:
            if tick % 12 == 0: Account.background_plan_tick()
            if tick % 360 == 0 and not State.session_data.get("connected") and not Connection.is_vpn_paused(): Networking.refresh_user_insights(force=False)
            if Connection.is_vpn_paused() or not State.session_data.get("connected") or State.reconnect_queued.is_set() or (State.session_data.get("connection_text") or "").startswith("Connecting"): continue
            stats = State.send_command("tunnel-stats", timeout=8)
            if not stats or stats.get("suc") != True: continue
            update_monitor_usage(stats)
            in_connect_grace = (time.monotonic() - State.connect_monotonic_time) < 15.0
            since_resume = stats.get("seconds_since_resume")
            in_resume_grace = (since_resume is not None and since_resume < 12.0)
            is_ovpn_session = (State.session_data.get("protocol") == "openvpn") or (stats.get("protocol") == "openvpn")
            if handle_network_change(is_ovpn_session, in_connect_grace): continue
            if since_resume is not None and 4.0 <= since_resume <= 14.0 and not Networking.tunnel_check(timeout=2.0):
                State.warnMessage("Tunnel unresponsive after system wake; reconnecting..")
                Connection.differ_from_status_action2()
                continue
            if handle_pq_rekey(stats, is_ovpn_session): continue
            hs_age = stats.get("handshake_age")
            if hs_age is not None and hs_age > 175.0: Networking.tunnel_check(timeout=1.5)
            current_server = State.session_data.get("server")
            if isinstance(current_server, dict): State.session_data["server_health"] = Account.evaluate_server_health(current_server, hs_age)
            if check_loss_protection(stats, is_ovpn_session, in_connect_grace, in_resume_grace, tick): continue
            if tick % 12 == 0: check_server_health(current_server, is_ovpn_session, hs_age)
        except Exception: pass
