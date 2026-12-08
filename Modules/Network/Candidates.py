"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import time
import zlib
import typing
from Modules.Core import State, ServerCache, Account
from Modules.Network import Networking, PostQuantum

# Runtime
def convert_to_channel(hostname: str) -> int: return ((zlib.crc32(hostname.encode("utf-8")) & 0xffffffff) % 10) + 1
def is_connect_cancelled() -> bool: return State.session_data.get("connection_text") == "Not Connected" and State.session_data.get("connected") == False
def is_openvpn_protocol(proto: str) -> bool: return str(proto or "").lower() in ("openvpn", "openvpn_tcp", "openvpn_udp")
def resolve_connection_protocols(configured_proto: str, is_obfuscated: bool) -> list[str]:
    p = (configured_proto or "auto").lower()
    if is_obfuscated: return [p] if p in ("openvpn_tcp", "openvpn_udp") else ["openvpn"]
    if p == "wireguard": return ["wireguard"]
    if p in ("openvpn", "openvpn_tcp", "openvpn_udp"): return [p]
    return ["wireguard", "openvpn"]
def target_is_obfuscated(exact_mode: str, server_target: str, active_group_key: str) -> bool:
    if active_group_key == "obfuscated": return True
    if exact_mode == "group" and str(server_target or "").split("|||", 1)[0] == "obfuscated": return True
    return False
def fetch_server_recommendations(url: str, timeout: float=10.0, disconnect_func=None):
    resp = State.requests.get(url, timeout=timeout)
    if resp.ok and isinstance(resp.json, list): return resp
    if State.send_command("connection-status", timeout=5).get("active") == True:
        State.warnMessage("API unreachable over current tunnel; disconnecting stale tunnel and retrying..")
        if disconnect_func: disconnect_func(only_disconnect=True)
        else: State.send_command("combined-disconnect", timeout=30)
        deadline = time.monotonic() + 6.0
        while time.monotonic() < deadline and not Networking.tunnel_check(timeout=1.5): time.sleep(0.3)
        resp = State.requests.get(url, timeout=timeout)
    return resp
def lookup_specific_server_candidates(disconnect_func=None) -> tuple[list, typing.Optional[str]]:
    server_list_path = os.path.join(State.app_data_path, "NordServerIDCache.json")
    if not os.path.exists(server_list_path): ServerCache.run_cache(force=True)
    if not os.path.exists(server_list_path): return [], "Unable to find NordVPN server list."
    server_id_list = ServerCache.load_cached_server_ids()
    server_id = server_id_list.get(State.config_data.get("server")) if isinstance(server_id_list, dict) else None
    if not server_id: return [], "Unable to find NordVPN server."
    resp = fetch_server_recommendations(f"https://api.nordvpn.com/v1/servers?{State.server_filter}&filters[servers.id]={server_id}&limit=1", disconnect_func=disconnect_func)
    if resp.ok and isinstance(resp.json, list) and resp.json: servers = resp.json
    else: servers = [s for s in ServerCache.load_cached_servers() if isinstance(s, dict) and s.get("id") == server_id]
    if not servers: return [], "Unable to get NordVPN server recommendations."
    return servers, None
def get_tech_filter(proto_mode: str, is_obfuscated: bool) -> str:
    if proto_mode == "wireguard": return State.wireguard_tech_filter
    if is_obfuscated: return ""
    if proto_mode == "openvpn_udp": return State.openvpn_udp_tech_filter
    return State.openvpn_tcp_tech_filter
def query_recommendations_fallback(prefix_url: str, tech_filter: str, suffix_url: str, proto_mode: str, timeout: float=10.0, disconnect_func=None) -> list:
    resp = fetch_server_recommendations(f"{prefix_url}{tech_filter}{suffix_url}", timeout=timeout, disconnect_func=disconnect_func)
    if resp.ok and isinstance(resp.json, list) and resp.json: return resp.json
    if proto_mode == "openvpn" and tech_filter:
        resp_udp = fetch_server_recommendations(f"{prefix_url}{State.openvpn_udp_tech_filter}{suffix_url}", timeout=timeout, disconnect_func=disconnect_func)
        if resp_udp.ok and isinstance(resp_udp.json, list): return resp_udp.json
    return resp.json if (resp.ok and isinstance(resp.json, list)) else []
def find_cached_entity_id(cache_filename: str, run_fn, load_fn, target_name: str, missing_err: str, id_err: str) -> tuple[typing.Optional[int], typing.Optional[str]]:
    cache_path = os.path.join(State.app_data_path, cache_filename)
    if not os.path.exists(cache_path): run_fn(force=True)
    if not os.path.exists(cache_path): return None, missing_err
    items = load_fn()
    if isinstance(items, list):
        for item in items:
            if isinstance(item, dict) and item.get("name") == target_name: return item.get("id"), None
    return None, id_err
def fetch_group_candidates(proto_mode: str, tech_filter: str, coord_query: str, disconnect_func) -> tuple[list, typing.Optional[str], bool, typing.Optional[int], typing.Optional[str]]:
    raw_group_target = str(State.config_data.get("server") or "all")
    if "|||" in raw_group_target: group_key, group_country = raw_group_target.split("|||", 1); group_country_norm = group_country.replace(" ", "")
    else: group_key, group_country, group_country_norm = raw_group_target, "", None
    sel_group_id = State.nord_server_groups.get(group_key, (None, None))[1]
    country_filter = ""
    if group_country:
        country_list_path = os.path.join(State.app_data_path, "NordCountryCache.json")
        if not os.path.exists(country_list_path): ServerCache.run_cache(force=True)
        country_list_raw = ServerCache.load_cached_countries()
        if isinstance(country_list_raw, list):
            for c in country_list_raw:
                if isinstance(c, dict) and c.get("name") == group_country: country_filter = f"&filters[country_id]={c.get('id')}"; break
    group_query = f"&filters[servers_groups]={sel_group_id}" if sel_group_id is not None else ""
    all_servers = query_recommendations_fallback(f"https://api.nordvpn.com/v1/servers/recommendations?{State.server_filter}{country_filter}", tech_filter, f"{group_query}{coord_query}&limit=100", proto_mode, disconnect_func=disconnect_func)
    from_cache = False
    if not all_servers:
        from_cache = True
        all_servers = Networking.rank_servers_by_penalty([s for s in ServerCache.load_cached_servers() if ServerCache.server_has_group_id(s, sel_group_id) and (not group_country or ServerCache.get_server_location(s)[0] == group_country) and ServerCache.server_supports_protocol(s, proto_mode)])[:100]
    if not all_servers: return [], "Unable to get NordVPN specialty server recommendations.", from_cache, sel_group_id, group_country_norm
    return all_servers, None, from_cache, sel_group_id, group_country_norm
def fetch_location_candidates(exact_mode: str, proto_mode: str, active_group_id, tech_filter: str, group_filter: str, coord_query: str, disconnect_func) -> tuple[list, typing.Optional[str], bool]:
    extra_filter = ""
    loc_idx = None
    target_name = State.config_data.get("server")
    if exact_mode == "country":
        country_id, err = find_cached_entity_id("NordCountryCache.json", ServerCache.run_cache, ServerCache.load_cached_countries, target_name, "Unable to find NordVPN country list.", "Unable to get NordVPN country ID.")
        if err: return [], err, False
        extra_filter = f"&filters[country_id]={country_id}"
        loc_idx = 0
    elif exact_mode == "city":
        city_id, err = find_cached_entity_id("NordCityCache.json", ServerCache.run_cache, ServerCache.load_cached_cities, target_name, "Unable to find NordVPN city list.", "Unable to get NordVPN city ID.")
        if err: return [], err, False
        extra_filter = f"&filters[country_city_id]={city_id}"
        loc_idx = 1
    all_servers = query_recommendations_fallback(f"https://api.nordvpn.com/v1/servers/recommendations?{State.server_filter}{extra_filter}", tech_filter, f"{group_filter}{coord_query}&limit=100", proto_mode, disconnect_func=disconnect_func)
    from_cache = False
    if not all_servers:
        from_cache = True
        all_servers = Networking.rank_servers_by_penalty([
            s for s in ServerCache.load_cached_servers()
            if (loc_idx is None or ServerCache.get_server_location(s)[loc_idx] == target_name)
            and ServerCache.server_has_group_id(s, active_group_id)
            and ServerCache.server_supports_protocol(s, proto_mode)
        ])[:100]
    if not all_servers: return [], "Unable to get NordVPN server recommendations.", from_cache
    return all_servers, None, from_cache
def fetch_asn_candidates(proto_mode: str, active_group_id, tech_filter: str, group_filter: str, coord_query: str, disconnect_func) -> tuple[list, typing.Optional[str], typing.Optional[str]]:
    ServerCache.load_server_asn_map()
    try: city_name, target_asn = (State.config_data.get("server") or "").rsplit("|||", 1)
    except Exception: return [], "Invalid ASN format given.", None
    city_id, err = find_cached_entity_id("NordCityCache.json", ServerCache.run_cache, ServerCache.load_cached_cities, city_name, "Unable to find NordVPN city list.", "Unable to get NordVPN city ID.")
    if err: return [], err, city_name
    city_servers = query_recommendations_fallback(f"https://api.nordvpn.com/v1/servers/recommendations?{State.server_filter}&filters[country_city_id]={city_id}", tech_filter, f"{group_filter}{coord_query}&limit=5000", proto_mode, timeout=15.0, disconnect_func=disconnect_func)
    if not city_servers: city_servers = [s for s in ServerCache.load_cached_servers() if ServerCache.get_server_location(s)[1] == city_name]
    all_servers = []
    for server in city_servers:
        if len(all_servers) >= 100: break
        if not isinstance(server, dict) or (active_group_id is not None and not ServerCache.server_has_group_id(server, active_group_id)) or not ServerCache.server_supports_protocol(server, proto_mode): continue
        server_ip = server.get("station")
        if server_ip and ServerCache.get_asn_name_from_ip(server_ip) == target_asn: all_servers.append(server)
    if State.cached_asn_data["loaded"]: ServerCache.unload_asn_index()
    if not all_servers: return [], f"No available servers found for {target_asn} in {city_name}.", city_name
    return Networking.rank_servers_by_penalty(all_servers), None, city_name
def prioritize_dedicated_ip(all_servers: list, target_gid, proto_mode: str, group_country_norm: str, disconnect_func) -> list:
    if target_gid != 9: return all_servers
    dip_ids = Account.get_dedicated_ip_server_ids()
    if not dip_ids: return all_servers
    dip_set = set(dip_ids)
    have_ids = {s.get("id") for s in all_servers if s.get("id") in dip_set}
    missing_ids = [sid for sid in dip_ids if sid not in have_ids]
    if missing_ids:
        cached_map = {s.get("id"): s for s in ServerCache.load_cached_servers() if isinstance(s, dict) and s.get("id") is not None}
        extra_dip = []
        for sid in missing_ids:
            server = cached_map.get(sid)
            if server is None:
                try:
                    resp = fetch_server_recommendations(f"https://api.nordvpn.com/v1/servers?{State.server_filter}&filters[servers.id]={sid}&limit=1", disconnect_func=disconnect_func)
                    if resp.ok and isinstance(resp.json, list) and resp.json and isinstance(resp.json[0], dict): server = resp.json[0]
                except Exception: server = None
            if isinstance(server, dict) and ServerCache.server_supports_protocol(server, proto_mode) and (not group_country_norm or ServerCache.get_server_location(server)[0].replace(" ", "") == group_country_norm): extra_dip.append(server)
        if extra_dip: all_servers = extra_dip + all_servers
    assigned = [s for s in all_servers if s.get("id") in dip_set]
    others_dip = [s for s in all_servers if s.get("id") not in dip_set]
    return (assigned + others_dip) if assigned else all_servers
def filter_server_candidates(all_servers: list, from_cache: bool) -> list:
    if State.excluded_maintenance_hosts:
        non_excluded = [s for s in all_servers if s.get("hostname") not in State.excluded_maintenance_hosts]
        if non_excluded: all_servers = non_excluded
    if State.config_data.get("connection_channel"):
        channeled_list = [s for s in all_servers if s.get("hostname") and convert_to_channel(s["hostname"]) == State.config_data.get("connection_channel")]
        if channeled_list: all_servers = channeled_list
    if len(all_servers) > 1:
        if State.check_load_swapping():
            threshold = State.config_data.get("load_swapping_threshold", 50)
            low_load = [s for s in all_servers if (s.get("load") if isinstance(s.get("load"), (int, float)) else 100) < threshold]
            if low_load: all_servers = low_load
        if from_cache: all_servers = Networking.rank_servers_by_penalty(all_servers)
        if State.last_swapped_server_id is not None:
            others = [s for s in all_servers if s.get("id") != State.last_swapped_server_id]
            if others: all_servers = others + [s for s in all_servers if s.get("id") == State.last_swapped_server_id]
            State.last_swapped_server_id = None
    return all_servers
def fetch_protocol_candidates(proto_mode: str, exact_mode: str, active_group_key: str, active_group_id, group_filter: str, coord_query: str, is_obfuscated: bool, preloaded_specific: list=None, disconnect_func=None) -> tuple[list, typing.Optional[str], typing.Optional[int], typing.Optional[str], typing.Optional[str]]:
    tech_filter = get_tech_filter(proto_mode, is_obfuscated)
    should_filter, from_cache = False, False
    asn_city_name, sel_group_id, group_country_norm = None, None, None
    if exact_mode == "group":
        all_servers, err, from_cache, sel_group_id, group_country_norm = fetch_group_candidates(proto_mode, tech_filter, coord_query, disconnect_func)
        if err: return [], err, sel_group_id, group_country_norm, asn_city_name
        should_filter = True
    elif exact_mode == "asn":
        all_servers, err, asn_city_name = fetch_asn_candidates(proto_mode, active_group_id, tech_filter, group_filter, coord_query, disconnect_func)
        if err: return [], err, sel_group_id, group_country_norm, asn_city_name
        should_filter = True
    elif exact_mode == "server":
        if preloaded_specific: all_servers = list(preloaded_specific)
        else:
            all_servers, err_msg = lookup_specific_server_candidates(disconnect_func=disconnect_func)
            if err_msg: return [], err_msg, sel_group_id, group_country_norm, asn_city_name
    else:
        all_servers, err, from_cache = fetch_location_candidates(exact_mode, proto_mode, active_group_id, tech_filter, group_filter, coord_query, disconnect_func)
        if err: return [], err, sel_group_id, group_country_norm, asn_city_name
        should_filter = True
    all_servers = [s for s in all_servers if isinstance(s, dict)]
    target_gid = sel_group_id if exact_mode == "group" else active_group_id
    all_servers = prioritize_dedicated_ip(all_servers, target_gid, proto_mode, group_country_norm, disconnect_func)
    if should_filter: all_servers = filter_server_candidates(all_servers, from_cache)
    return all_servers, None, sel_group_id, group_country_norm, asn_city_name
def candidate_matches_target(server: dict, exact_mode: str, sel_group_id, group_country_norm: str, target_server_cfg: str, target_norm: str, asn_city_norm: str) -> tuple[bool, str, str]:
    shortened_name = server["name"].replace(" ", "").replace("#", "")
    raw_country, raw_city = ServerCache.get_server_location(server)
    country_name = raw_country.replace(" ", "")
    city_name = raw_city.replace(" ", "")
    if exact_mode == "group":
        ok = ServerCache.server_has_group_id(server, sel_group_id) and (not group_country_norm or country_name == group_country_norm)
        return ok, shortened_name, city_name
    if target_server_cfg not in ("auto", None):
        matched = shortened_name == target_norm or city_name == target_norm or country_name == target_norm or (asn_city_norm is not None and city_name == asn_city_norm)
        return matched, shortened_name, city_name
    return True, shortened_name, city_name
def build_wg_payload(shortened_name: str, city_name: str, server: dict, wg_pub_key: str, pq_res, connect_info: dict) -> dict:
    return {
        "tunnel_config": {
            "label": f"{shortened_name}.{city_name}",
            "private_key": pq_res["wg_secret_b64"] if pq_res else State.private_key,
            "public_key": wg_pub_key,
            "preshared_key": pq_res["pq_shared_b64"] if pq_res else None,
            "endpoint_ip": server.get("station"),
            "endpoint_port": 51820,
            "dns": connect_info["dns"],
            "mtu": connect_info["mtu"],
            "allowed_ips": connect_info["allowed_ips_str"],
            "persistent_keepalive": connect_info["keepalive_val"],
        },
        "nrpt_dns_lock": connect_info["nrpt_enabled"],
        "dns_servers": connect_info["dns"],
        "instant_reject_ipv6": connect_info["reject_v6_enabled"],
        "split_lan": connect_info["split_lan_enabled"],
        "reject_ipv6_cidrs": connect_info["reject_v6_cidrs"],
    }
def run_wg_pq_handshake(server: dict, wg_pub_key: str, result: dict) -> tuple[typing.Optional[dict], bool]:
    try: return PostQuantum.fetch_keys(server.get("station"), 51820, State.private_key, wg_pub_key, timeout=6.0), True
    except Exception as pq_err:
        State.warnMessage(f"Post-Quantum handshake failed on {server['name']}: {pq_err}")
        result["attempts"] += 1
        result["pq_failures"] += 1
        if is_connect_cancelled(): return None, False
        if not result["checked_ens"] and Networking.tunnel_check(timeout=1.5):
            result["checked_ens"] = True
            ens_state, ens_msg = Account.verify_account_ens_state()
            if ens_state == "unauthenticated":
                result["abort"] = (ens_msg, "Access Token Revoked")
                return None, False
            elif ens_state == "expired":
                result["abort"] = (ens_msg, "NordVPN Plan Expired")
                return None, False
            elif ens_state == "key_rotated":
                State.warnMessage("ENS: NordLynx private key rotated on account; retrying Post-Quantum handshake..")
                try:
                    pq_res = PostQuantum.fetch_keys(server.get("station"), 51820, State.private_key, wg_pub_key, timeout=6.0)
                    if pq_res: return pq_res, True
                except Exception: pass
        return None, False
def diagnose_wg_failure(server: dict, wg_pub_key: str, server_use_pq: bool, shortened_name: str, city_name: str, stats: dict, pq_res, connect_info: dict, result: dict, state_counters: dict, verify_func, disconnect_func):
    State.warnMessage(f"Tunnel handshake/connectivity check failed on {server['name']}; running ENS diagnostic..")
    disconnect_func(only_disconnect=True)
    net_deadline = time.monotonic() + 3.0
    while time.monotonic() < net_deadline and not Networking.tunnel_check(timeout=1.5): time.sleep(0.25)
    if stats.get("has_handshake") != False: return "continue"
    if not Networking.tunnel_check(timeout=1.5):
        State.warnMessage("Internet connectivity unavailable while diagnosing handshake failure.")
        return "break"
    server_chk = State.requests.get(f"https://api.nordvpn.com/v1/servers?{State.server_filter}&filters[servers.id]={server['id']}&limit=1", timeout=6)
    if server_chk.ok and isinstance(server_chk.json, list):
        matched_srv = next((item for item in server_chk.json if item.get("id") == server.get("id")), None)
        if matched_srv is None or matched_srv.get("status") != "online" or ServerCache.get_wireguard_public_key(matched_srv) is None:
            Networking.exclude_maintenance_host(server.get("hostname", ""))
            State.warnMessage(f"ENS: Server {server['name']} entered maintenance; going to next server..")
            result["attempts"] = max(0, result["attempts"] - 1)
            return "continue"
    if not result["checked_ens"]:
        result["checked_ens"] = True
        ens_state, ens_msg = Account.verify_account_ens_state()
        if ens_state == "unauthenticated":
            result["abort"] = (ens_msg, "Access Token Revoked")
            return "abort"
        elif ens_state == "expired":
            result["abort"] = (ens_msg, "NordVPN Plan Expired")
            return "abort"
        elif ens_state == "key_rotated":
            State.warnMessage("ENS: NordLynx private key rotated on account; retrying server..")
            if server_use_pq:
                try: pq_res = PostQuantum.fetch_keys(server.get("station"), 51820, State.private_key, wg_pub_key, timeout=6.0)
                except Exception: pq_res = None
            vpn_res2 = State.send_command("install-wire-tunnel", build_wg_payload(shortened_name, city_name, server, wg_pub_key, pq_res, connect_info), timeout=35)
            if vpn_res2 and vpn_res2.get("suc") == True:
                ok2, stats2 = verify_func(timeout=7.0)
                if ok2:
                    result["server"] = server
                    result["stats"] = stats2
                    result["pq_res"] = pq_res
                    result["wg_pub"] = wg_pub_key
                    result["transport"] = "NordLynx"
                    return "connected"
                disconnect_func(only_disconnect=True)
    state_counters["zero_hs"] += 1
    if state_counters["zero_hs"] >= 2:
        State.warnMessage("ENS: Multiple online NordLynx servers returned no handshake; stopping retries to avoid extending session cooldown.")
        result["abort"] = ("Too many active sessions or connection attempts (NordVPN allows up to 10 simultaneous devices). Wait a moment before retrying.", "Session Limit Reached")
        result["prompt_session_limit"] = True
        return "abort"
    return "continue"
def connect_wireguard_candidates(all_server_recommendations: list, exact_mode: str, sel_group_id, group_country_norm: str, asn_city_norm: str, connect_info: dict, max_attempts: int, checked_account_ens: bool, verify_func=None, disconnect_func=None) -> dict:
    result = {"server": None, "stats": {}, "pq_res": None, "wg_pub": "", "transport": None, "attempts": 0, "pq_failures": 0, "tunnel_touched": connect_info["tunnel_touched"], "abort": None, "prompt_session_limit": False, "checked_ens": checked_account_ens}
    state_counters = {"zero_hs": 0}
    use_pq = State.check_post_quantum()
    for server in all_server_recommendations:
        if result["attempts"] >= max_attempts: break
        if not isinstance(server.get("name"), str) or not server["name"]: continue
        matched, shortened_name, city_name = candidate_matches_target(server, exact_mode, sel_group_id, group_country_norm, connect_info["target_server_cfg"], connect_info["target_norm"], asn_city_norm)
        if not matched: continue
        if is_connect_cancelled(): break
        if server.get("status") != "online":
            State.mainMessage(f"Server offline: {server['name']}")
            continue
        wg_pub_key = ServerCache.get_wireguard_public_key(server)
        if not wg_pub_key:
            State.mainMessage(f"WireGuard pivot offline on: {server['name']}")
            continue
        State.mainMessage(f"Attempting connection for: {server['name']}")
        server_use_pq = use_pq and not ServerCache.server_has_group_id(server, 9) and not (exact_mode == "group" and sel_group_id == 9)
        if use_pq and not server_use_pq: State.warnMessage(f"Skipping Post-Quantum Encryption for Dedicated IP server: {server['name']}")
        pq_res = None
        if server_use_pq:
            pq_res, pq_ok = run_wg_pq_handshake(server, wg_pub_key, result)
            if result["abort"] or is_connect_cancelled(): break
            if not pq_ok: continue
        legacy_conf = os.path.join(State.app_data_path, "NordWireConnect.conf")
        if os.path.exists(legacy_conf):
            try: os.remove(legacy_conf)
            except Exception: pass
        if is_connect_cancelled(): break
        result["tunnel_touched"] = True
        vpn_res = State.send_command("install-wire-tunnel", build_wg_payload(shortened_name, city_name, server, wg_pub_key, pq_res, connect_info), timeout=35)
        result["attempts"] += 1
        if not (vpn_res and vpn_res.get("suc") == True):
            State.warnMessage(f"Failed to install WireGuard tunnel for server: {server['name']}")
            continue
        State.mainMessage(f"Added WireGuard tunnel for server: {server['name']}; verifying handshake..")
        ok, stats = verify_func(timeout=7.0)
        if ok:
            result.update({"server": server, "stats": stats, "pq_res": pq_res, "wg_pub": wg_pub_key, "transport": "NordLynx"})
            break
        action = diagnose_wg_failure(server, wg_pub_key, server_use_pq, shortened_name, city_name, stats, pq_res, connect_info, result, state_counters, verify_func, disconnect_func)
        if action in ("connected", "break", "abort"): break
    return result
def build_ovpn_payload(shortened_name: str, city_name: str, server: dict, ovpn_ports: list, ovpn_proto: str, current_user: str, current_pass: str, ovpn_crypto: dict, connect_info: dict) -> dict:
    return {
        "tunnel_config": {
            "label": f"{shortened_name}.{city_name}",
            "endpoint_ip": server.get("station"),
            "endpoint_port": ovpn_ports[0],
            "endpoint_ports": list(ovpn_ports),
            "ovpn_proto": ovpn_proto,
            "hostname": server.get("hostname"),
            "ovpn_username": current_user,
            "ovpn_password": current_pass,
            "ca_pem": ovpn_crypto["ca_pem"],
            "tls_auth_pem": ovpn_crypto["tls_auth_pem"],
            "dns": connect_info["dns"],
            "split_lan": connect_info["split_lan_enabled"],
            "bypass_cidrs": connect_info["bypass_cidrs"],
        },
        "nrpt_dns_lock": connect_info["nrpt_enabled"],
        "dns_servers": connect_info["dns"],
        "instant_reject_ipv6": connect_info["reject_v6_enabled"],
        "split_lan": connect_info["split_lan_enabled"],
        "reject_ipv6_cidrs": connect_info["reject_v6_cidrs"],
    }
def connect_openvpn_candidates(current_protocol: str, all_server_recommendations: list, exact_mode: str, sel_group_id, group_country_norm: str, asn_city_norm: str, connect_info: dict, max_attempts: int, checked_account_ens: bool, verify_func=None, disconnect_func=None) -> dict:
    result = {"server": None, "stats": {}, "transport": None, "attempts": 0, "tunnel_touched": connect_info["tunnel_touched"], "abort": None, "err": None, "checked_ens": checked_account_ens}
    ovpn_user, ovpn_pass = Account.get_openvpn_credentials()
    if not ovpn_user or not ovpn_pass:
        result["err"] = "Unable to obtain OpenVPN service credentials. Please re-enter your Access Token."
        return result
    first_host = next((x.get("hostname") for x in all_server_recommendations if x.get("hostname")), None)
    ovpn_crypto = Networking.fetch_openvpn_crypto_materials(hostname=first_host)
    if not ovpn_crypto:
        result["err"] = "Unable to fetch OpenVPN CA certificate and TLS-Auth key from NordCDN."
        return result
    ovpn_auth_failures = 0
    stop_auth_loop = False
    for server in all_server_recommendations:
        if result["attempts"] >= max_attempts or stop_auth_loop: break
        if not isinstance(server.get("name"), str) or not server["name"]: continue
        matched, shortened_name, city_name = candidate_matches_target(server, exact_mode, sel_group_id, group_country_norm, connect_info["target_server_cfg"], connect_info["target_norm"], asn_city_norm)
        if not matched: continue
        if is_connect_cancelled(): break
        if server.get("status") != "online":
            State.mainMessage(f"Server offline: {server['name']}")
            continue
        has_tcp, has_udp = ServerCache.get_openvpn_transports(server)
        if current_protocol == "openvpn_tcp": transports = [("tcp-client", [1231, 1232, 1233, 1234, 443])] if has_tcp else []
        elif current_protocol == "openvpn_udp": transports = [("udp", [1194, 1231, 1232, 1233, 1234])] if has_udp else []
        else: transports = ([("tcp-client", [1231, 1232, 1233, 1234, 443])] if has_tcp else []) + ([("udp", [1194, 1231, 1232, 1233, 1234])] if has_udp else [])
        if not transports: continue
        for ovpn_proto, ovpn_ports in transports:
            if is_connect_cancelled(): break
            transport_label = "TCP" if ovpn_proto == "tcp-client" else "UDP"
            State.mainMessage(f"Attempting OpenVPN ({transport_label}) connection for: {server['name']}")
            result["tunnel_touched"] = True
            vpn_res = State.send_command("install-openvpn-tunnel", build_ovpn_payload(shortened_name, city_name, server, ovpn_ports, ovpn_proto, ovpn_user, ovpn_pass, ovpn_crypto, connect_info), timeout=35)
            result["attempts"] += 1
            if is_connect_cancelled():
                if vpn_res and vpn_res.get("suc") == True: disconnect_func(only_disconnect=True)
                break
            if vpn_res and vpn_res.get("suc") == True:
                State.mainMessage(f"Started OpenVPN ({transport_label}) tunnel for server: {server['name']}; verifying connectivity..")
                ok, stats = verify_func(timeout=7.0)
                if ok:
                    result.update({"server": server, "stats": stats, "transport": transport_label})
                    break
                disconnect_func(only_disconnect=True)
                State.warnMessage(f"OpenVPN ({transport_label}) connectivity verification failed on {server['name']}.")
            elif vpn_res and vpn_res.get("auth_failed"):
                State.warnMessage(f"OpenVPN ({transport_label}) authentication failed on {server['name']}.")
                ovpn_auth_failures += 1
                if not result["checked_ens"]:
                    result["checked_ens"] = True
                    ens_state, ens_msg = Account.verify_account_ens_state()
                    if ens_state == "unauthenticated":
                        result["abort"] = (ens_msg, "Access Token Revoked")
                        return result
                    elif ens_state == "expired":
                        result["abort"] = (ens_msg, "NordVPN Plan Expired")
                        return result
                    elif ens_state == "ovpn_rotated":
                        ovpn_user, ovpn_pass = Account.get_openvpn_credentials()
                        ovpn_auth_failures = 0
                        State.warnMessage("ENS: OpenVPN credentials rotated on account; retrying server..")
                        vpn_res2 = State.send_command("install-openvpn-tunnel", build_ovpn_payload(shortened_name, city_name, server, ovpn_ports, ovpn_proto, ovpn_user, ovpn_pass, ovpn_crypto, connect_info), timeout=35)
                        if vpn_res2 and vpn_res2.get("suc") == True:
                            ok2, stats2 = verify_func(timeout=7.0)
                            if ok2:
                                result.update({"server": server, "stats": stats2, "transport": transport_label})
                                break
                            disconnect_func(only_disconnect=True)
                        elif vpn_res2 and vpn_res2.get("auth_failed"): ovpn_auth_failures += 1
                if ovpn_auth_failures >= 2:
                    State.warnMessage("ENS: Multiple OpenVPN servers rejected authentication; stopping retries to avoid extending session cooldown.")
                    result["err"] = "NordVPN rejected OpenVPN authentication across multiple servers (session limit reached or invalid OpenVPN credentials). Wait a moment before retrying or re-enter your Access Token."
                    stop_auth_loop = True
                    break
            else:
                detail = (vpn_res.get("err") or vpn_res.get("res")) if isinstance(vpn_res, dict) else "connection failed"
                State.warnMessage(f"OpenVPN ({transport_label}) connection failed on {server['name']}: {detail}")
        if result["server"] or stop_auth_loop: break
    return result
