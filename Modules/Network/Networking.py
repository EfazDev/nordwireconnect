"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import re
import ssl
import math
import time
import json
import socket
import random
import typing
import functools
import ipaddress
import threading
import http.client
import urllib.parse
import urllib.request
import concurrent.futures
from Modules import System
from Modules.Core import State

# Runtime
def fetch_cybersec_threat_protection_ips() -> typing.List[str]:
    now = time.time()
    if State.cached_cybersec_ips["ips"] and (now - State.cached_cybersec_ips["updated_at"]) < 1800: return list(State.cached_cybersec_ips["ips"])
    try:
        response = State.requests.get("https://downloads.nordcdn.com/configs/dns/cybersec.json", timeout=10)
        if response.ok and isinstance(response.json, dict) and isinstance(response.json.get("servers"), list):
            ips = [ip for ip in response.json.get("servers") if State.requests.get_if_ip(ip)]
            if ips:
                State.cached_cybersec_ips = {"ips": ips, "updated_at": now}
                return list(ips)
    except Exception as e: State.errorMessage(f"Unable to fetch Threat Protection DNS IPs: {State.trace(e)}")
    return ["103.86.96.108", "103.86.99.108"]
def resolve_tunnel_dns() -> str:
    if State.check_threat_protection_lite():
        ips = list(fetch_cybersec_threat_protection_ips())
        if len(ips) > 1: random.shuffle(ips)
        return ", ".join(ips)
    raw_dns = State.config_data.get("dns", "103.86.96.100, 103.86.99.100") or "103.86.96.100, 103.86.99.100"
    tokens = [x.strip() for x in raw_dns.split(",") if x.strip()]
    if len(tokens) > 1 and all(t in ("103.86.96.100", "103.86.99.100") for t in tokens):
        random.shuffle(tokens)
        return ", ".join(tokens)
    return raw_dns
def resolve_nordlynx_mtu(force_gw: bool=False) -> int:
    cur_mtu = State.config_data.get("mtu", None)
    if isinstance(cur_mtu, int) and 1280 <= cur_mtu <= 1500: mtu_val = cur_mtu
    else:
        gw_mtu = 1500
        try: gw_mtu = State.system_class.get_physical_gateway_mtu(force=force_gw) if force_gw else State.system_class.get_physical_gateway_mtu()
        except TypeError:
            try: gw_mtu = State.system_class.get_physical_gateway_mtu()
            except Exception: pass
        except Exception: pass
        mtu_val = max(1280, min(1420, gw_mtu - 80))
    State.active_tunnel_mtu = mtu_val
    return mtu_val
def get_active_conf_dns() -> str:
    try:
        meta = State.send_command("active-tunnel-meta", timeout=5)
        if isinstance(meta, dict) and isinstance(meta.get("dns"), str) and meta["dns"].strip(): return meta["dns"].strip()
    except Exception: pass
    return resolve_tunnel_dns()
def get_active_conf_mtu() -> int:
    try:
        meta = State.send_command("active-tunnel-meta", timeout=5)
        if isinstance(meta, dict) and isinstance(meta.get("mtu"), int) and not isinstance(meta.get("mtu"), bool):
            if 1280 <= meta["mtu"] <= 1500: return meta["mtu"]
    except Exception: pass
    return resolve_nordlynx_mtu()
def df_ping_check(host: str, payload: int, timeout_ms: int=600) -> tuple[bool, bool]:
    try:
        res = System.shell_run(["ping", host, "-n", "1", "-w", str(timeout_ms), "-f", "-l", str(payload)], timeout=2)
        out = ((res.stdout or "") + "\n" + (res.stderr or "")).lower()
        frag = ("fragment" in out) or ("too big" in out) or (res.returncode != 0 and "df" in out)
        ok = (res.returncode == 0) and ("ttl=" in out) and (not frag)
        return ok, frag
    except Exception: return False, False
def probe_tunnel_path_mtu(initial_mtu: int) -> int:
    if initial_mtu <= 1280: return 1280
    target_host = "1.1.1.1"
    ok, frag = df_ping_check("1.1.1.1", initial_mtu - 28)
    if ok: return initial_mtu
    if not frag:
        ok2, frag2 = df_ping_check("8.8.8.8", initial_mtu - 28)
        if ok2: return initial_mtu
        frag = frag or frag2
        if frag2: target_host = "8.8.8.8"
    if not frag:
        ok_min, _ = df_ping_check("1.1.1.1", 1280 - 28)
        if ok_min: target_host = "1.1.1.1"
        else:
            ok_min2, _ = df_ping_check("8.8.8.8", 1280 - 28)
            if ok_min2: target_host = "8.8.8.8"
            else: return initial_mtu
        frag = True
    candidates = [c for c in (1412, 1400, 1392, 1380, 1360, 1348, 1320, 1280) if c < initial_mtu]
    lo, hi, best = 0, len(candidates) - 1, None
    while lo <= hi:
        mid = (lo + hi) // 2
        ok_cand, _ = df_ping_check(target_host, candidates[mid] - 28)
        if ok_cand: best = candidates[mid]; hi = mid - 1
        else: lo = mid + 1
    return best if best is not None else (1280 if frag else initial_mtu)
def clamp_tunnel_path_mtu(initial_mtu: int) -> int:
    if State.config_data.get("mtu") is not None: return initial_mtu
    best_mtu = probe_tunnel_path_mtu(initial_mtu)
    if best_mtu < initial_mtu:
        if State.send_command("set-tunnel-mtu", {"mtu": best_mtu}, timeout=8).get("suc") == True:
            State.active_tunnel_mtu = best_mtu
            State.mainMessage(f"Clamped WireGuard tunnel MTU to {best_mtu} via Path MTU probe.")
            return best_mtu
    State.active_tunnel_mtu = initial_mtu
    return initial_mtu
def calculate_allowed_ips(include_ranges: list[str], exclude_ranges: list[str]) -> list[str]:
    inc = [ipaddress.ip_network(n) for n in include_ranges]
    excluded = [ipaddress.ip_network(n) for n in exclude_ranges]
    res = []
    for ver in [4, 6]:
        v_included = [i for i in inc if i.version == ver]
        v_excluded = [e for e in excluded if e.version == ver]
        ver_res = []
        for i in v_included:
            current_nets = [i]
            for e in v_excluded:
                new_nets = []
                for net in current_nets:
                    if net.overlaps(e):
                        intersection = max(net.network_address, e.network_address)
                        mask = max(net.prefixlen, e.prefixlen)
                        actual_exclusion = ipaddress.ip_network(f"{intersection}/{mask}")
                        new_nets.extend(list(net.address_exclude(actual_exclusion)))
                    else: new_nets.append(net)
                current_nets = new_nets
            ver_res.extend(current_nets)
        res.extend(ipaddress.collapse_addresses(ver_res))
    return [str(net) for net in res]
@functools.lru_cache(maxsize=32)
def compute_allowed_ips(split_lan: bool, leak_protection: bool=True, custom_subnets: tuple=()) -> str:
    if not split_lan and not custom_subnets:
        if leak_protection: return "0.0.0.0/0, ::/0"
        return "0.0.0.0/1, 128.0.0.0/1"
    protected_v4 = [ipaddress.ip_network("10.5.0.0/16"), ipaddress.ip_network("103.86.96.0/22"), ipaddress.ip_network("103.86.99.0/24")]
    v4_exclusions = []
    v6_exclusions = []
    if split_lan:
        v4_exclusions.extend([
            "10.0.0.0/14", "10.4.0.0/16", "10.6.0.0/15", "10.8.0.0/13",
            "10.16.0.0/12", "10.32.0.0/11", "10.64.0.0/10", "10.128.0.0/9",
            "172.16.0.0/12", "192.168.0.0/16", "169.254.0.0/16",
            "224.0.0.0/24", "239.255.255.250/32", "224.0.0.0/4", "255.255.255.255/32"
        ])
    for sub in custom_subnets:
        try: net = ipaddress.ip_network(str(sub).strip(), strict=False)
        except Exception: continue
        if net.prefixlen < 8: continue
        if net.version == 4:
            cur = [net]
            for p in protected_v4:
                nxt = []
                for c in cur:
                    if c.overlaps(p):
                        inter = max(c.network_address, p.network_address)
                        mask = max(c.prefixlen, p.prefixlen)
                        nxt.extend(list(c.address_exclude(ipaddress.ip_network(f"{inter}/{mask}"))))
                    else: nxt.append(c)
                cur = nxt
            v4_exclusions.extend(str(c) for c in cur)
        else: v6_exclusions.append(str(net))
    if v4_exclusions:
        v4_allowed = calculate_allowed_ips(["0.0.0.0/0"], v4_exclusions)
        v4_nets = [ipaddress.ip_network(n) for n in v4_allowed] + protected_v4
        v4_allowed = [str(n) for n in ipaddress.collapse_addresses(v4_nets)]
    else: v4_allowed = ["0.0.0.0/1", "128.0.0.0/1"]
    if leak_protection:
        v6_ex = ["::/16", "fc00::/7", "fe80::/10", "ff00::/8"] + v6_exclusions
        v6_allowed = calculate_allowed_ips(["::/0"], v6_ex)
        allowed = v4_allowed + v6_allowed
    else: allowed = v4_allowed
    return ", ".join(allowed)
@functools.lru_cache(maxsize=32)
def build_reject_ipv6_cidrs(split_lan: bool, custom_subnets: tuple=()) -> str:
    v6_ex = ["::/16", "fe80::/10", "ff00::/8"] + (["fc00::/7"] if split_lan else [])
    for sub in custom_subnets:
        try:
            net = ipaddress.ip_network(str(sub).strip(), strict=False)
            if net.version == 6 and net.prefixlen >= 8: v6_ex.append(str(net))
        except Exception: pass
    return ",".join(calculate_allowed_ips(["::/0"], v6_ex))
def compute_instant_reject_ipv6_cidrs(force_resolve: bool=False) -> str:
    return build_reject_ipv6_cidrs(bool(State.config_data.get("split_lan_routing", False)), get_effective_allowlisted_subnets(force_resolve=force_resolve))
def get_allowed_ips(force_resolve: bool=False) -> str:
    return compute_allowed_ips(bool(State.config_data.get("split_lan_routing", False)), bool(State.config_data.get("routing_leak_protection", True)), get_effective_allowlisted_subnets(force_resolve=force_resolve))
allowlist_domain_re = re.compile(r"^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+$")
def normalize_allowlist_domain(raw: str) -> typing.Optional[str]:
    s = str(raw or "").strip()
    if not s: return None
    if "://" in s or "/" in s:
        try: s = urllib.parse.urlparse(s if "://" in s else f"https://{s}").hostname or ""
        except Exception: return None
    elif s.count(":") == 1: s = s.split(":", 1)[0]
    host = s.strip().rstrip(".").lower()
    if not host or len(host) > 253: return None
    try:
        ipaddress.ip_address(host)
        return None
    except Exception: pass
    if not allowlist_domain_re.match(host): return None
    return host
def resolve_single_allowlist_domain(domain: str) -> list[str]:
    cidrs = []
    try:
        infos = socket.getaddrinfo(domain, None, 0, socket.SOCK_STREAM)
        seen = set()
        for _, _, _, _, sockaddr in infos:
            ip_str = str(sockaddr[0]).split("%", 1)[0]
            if ip_str in seen: continue
            seen.add(ip_str)
            try: ip_obj = ipaddress.ip_address(ip_str)
            except Exception: continue
            if ip_obj.is_unspecified or ip_obj.is_loopback or ip_obj.is_multicast or ip_obj.is_link_local: continue
            cidrs.append(f"{ip_obj}/32" if ip_obj.version == 4 else f"{ip_obj}/128")
            if len(cidrs) >= 16: break
    except Exception: cidrs = []
    return cidrs
def resolve_allowlisted_domains(domains: typing.Sequence[str]=None, force: bool=False) -> tuple[str, ...]:
    raw_list = list(State.config_data.get("allowlisted_domains") or []) if domains is None else list(domains)
    normalized_domains = []
    for item in raw_list:
        domain = normalize_allowlist_domain(item)
        if domain and domain not in normalized_domains: normalized_domains.append(domain)
        if len(normalized_domains) >= 64: break
    now = time.monotonic()
    domain_results = {}
    to_resolve = []
    for domain in normalized_domains:
        with State.allowlist_domain_lock: cached = State.resolved_allowlist_domain_ips.get(domain)
        if not force and isinstance(cached, dict) and (now - float(cached.get("updated_at") or 0.0)) < 300.0:
            domain_results[domain] = list(cached.get("ips") or [])
        else:
            to_resolve.append((domain, cached))
    if len(to_resolve) == 1:
        domain, cached = to_resolve[0]
        cidrs = resolve_single_allowlist_domain(domain)
        if cidrs:
            with State.allowlist_domain_lock: State.resolved_allowlist_domain_ips[domain] = {"ips": list(cidrs), "updated_at": now}
        elif isinstance(cached, dict): cidrs = list(cached.get("ips") or [])
        domain_results[domain] = cidrs
    elif len(to_resolve) > 1:
        with concurrent.futures.ThreadPoolExecutor(max_workers=min(8, len(to_resolve))) as pool:
            futures = {pool.submit(resolve_single_allowlist_domain, domain): (domain, cached) for domain, cached in to_resolve}
            for future, (domain, cached) in futures.items():
                try: cidrs = future.result()
                except Exception: cidrs = []
                if cidrs:
                    with State.allowlist_domain_lock: State.resolved_allowlist_domain_ips[domain] = {"ips": list(cidrs), "updated_at": now}
                elif isinstance(cached, dict): cidrs = list(cached.get("ips") or [])
                domain_results[domain] = cidrs
    resolved_all = []
    for domain in normalized_domains:
        for c in domain_results.get(domain, ()):
            if c not in resolved_all:
                resolved_all.append(c)
                if len(resolved_all) >= 64: return tuple(resolved_all)
    return tuple(resolved_all)
def get_effective_allowlisted_subnets(force_resolve: bool=False) -> tuple[str, ...]:
    out = []
    for x in (State.config_data.get("allowlisted_subnets") or []):
        tok = str(x).strip()
        if tok and tok not in out: out.append(tok)
    for c in resolve_allowlisted_domains(force=force_resolve):
        if c not in out: out.append(c)
    return tuple(out)
def get_physical_ipv4_set() -> frozenset:
    try:
        ips = socket.gethostbyname_ex(socket.gethostname())[2]
        return frozenset(ip for ip in ips if ip and not ip.startswith("10.5.") and not ip.startswith("127.") and not ip.startswith("169.254."))
    except Exception: return frozenset()
def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r_lat1, r_lon1, r_lat2, r_lon2 = math.radians(lat1), math.radians(lon1), math.radians(lat2), math.radians(lon2)
    d_lat = r_lat2 - r_lat1
    d_lon = r_lon2 - r_lon1
    a = (math.sin(d_lat / 2.0) ** 2) + math.cos(r_lat1) * math.cos(r_lat2) * (math.sin(d_lon / 2.0) ** 2)
    return 12742.0 * math.asin(min(1.0, math.sqrt(a)))
def refresh_user_insights(force: bool=False) -> dict:
    insights_path = os.path.join(State.app_data_path, "NordInsightsCache.json")
    if not State.cached_user_insights["loaded"] and os.path.exists(insights_path):
        try:
            with open(insights_path, "r", encoding="utf-8") as f: data = json.load(f)
            if isinstance(data, dict) and isinstance(data.get("latitude"), (int, float)) and isinstance(data.get("longitude"), (int, float)):
                State.cached_user_insights.update({"loaded": True, "latitude": float(data["latitude"]), "longitude": float(data["longitude"]), "country_code": str(data.get("country_code") or ""), "updated_at": float(data.get("updated_at") or 0.0)})
        except Exception: pass
    now = time.time()
    if State.session_data.get("connected") or State.send_command("connection-status", timeout=3).get("active") == True: return State.cached_user_insights
    if not force and State.cached_user_insights["loaded"] and (now - State.cached_user_insights["updated_at"]) < 1800: return State.cached_user_insights
    try:
        resp = State.requests.get("https://api.nordvpn.com/v1/helpers/ips/insights", timeout=6)
        if resp.ok and isinstance(resp.json, dict) and resp.json.get("protected") != True:
            lat = resp.json.get("latitude")
            lon = resp.json.get("longitude")
            if isinstance(lat, (int, float)) and isinstance(lon, (int, float)):
                State.cached_user_insights = {"loaded": True, "latitude": float(lat), "longitude": float(lon), "country_code": str(resp.json.get("country_code") or ""), "updated_at": now}
                State.write_json_atomic(insights_path, State.cached_user_insights)
    except Exception: pass
    return State.cached_user_insights
def get_coordinates_query() -> str:
    lat = State.cached_user_insights.get("latitude")
    lon = State.cached_user_insights.get("longitude")
    if isinstance(lat, (int, float)) and isinstance(lon, (int, float)): return f"&coordinates[longitude]={lon:.6f}&coordinates[latitude]={lat:.6f}"
    return ""
def get_server_geo(server: dict) -> tuple:
    locs = server.get("locations") if isinstance(server, dict) else None
    loc = locs[0] if isinstance(locs, list) and locs and isinstance(locs[0], dict) else {}
    country = loc.get("country") if isinstance(loc.get("country"), dict) else {}
    city = country.get("city") if isinstance(country.get("city"), dict) else {}
    lat = city.get("latitude")
    lon = city.get("longitude")
    cc = str(country.get("code") or "")
    hub = city.get("hub_score")
    return lat, lon, cc, hub
def rank_servers_by_penalty(servers: list) -> list:
    if not servers or len(servers) <= 1: return list(servers) if servers else []
    user_lat = State.cached_user_insights.get("latitude")
    user_lon = State.cached_user_insights.get("longitude")
    user_cc = str(State.cached_user_insights.get("country_code") or "").upper()
    has_coords = isinstance(user_lat, (int, float)) and isinstance(user_lon, (int, float))
    parsed = []
    distances = []
    for s in servers:
        if not isinstance(s, dict): continue
        srv_lat, srv_lon, srv_cc, srv_hub = get_server_geo(s)
        d = haversine_km(user_lat, user_lon, float(srv_lat), float(srv_lon)) if (has_coords and isinstance(srv_lat, (int, float)) and isinstance(srv_lon, (int, float))) else None
        if d is not None: distances.append(d)
        parsed.append((s, d, srv_cc, srv_hub))
    d_min = min(distances) if distances else 0.0
    d_max = max(distances) if distances else 0.0
    d_span = d_max - d_min
    scored = []
    for s, d, srv_cc, srv_hub in parsed:
        dist_p = 0.7 * (((d - d_min) / d_span) ** 0.5) if (d is not None and d_span > 1e-9) else 0.0
        f_load = max(0.0, float(s.get("load", 50) or 0)) / 10.0
        load_p = (f_load ** f_load) if f_load > 0 else 0.0
        country_p = 0.0 if (user_cc and srv_cc and user_cc == srv_cc.upper()) else 1.0
        hub_p = float(srv_hub) if isinstance(srv_hub, (int, float)) else 0.0
        total_p = dist_p + random.uniform(0.0, 0.05) - (country_p * hub_p) + load_p
        scored.append((total_p, s))
    scored.sort(key=lambda x: x[0])
    return [x[1] for x in scored]
def prune_excluded_hosts():
    now = time.monotonic()
    for h in [k for k, exp in State.excluded_maintenance_hosts.items() if exp <= now]: del State.excluded_maintenance_hosts[h]
def exclude_maintenance_host(hostname: str, ttl: float=900.0):
    if hostname: State.excluded_maintenance_hosts[hostname] = time.monotonic() + ttl
probe_executor = concurrent.futures.ThreadPoolExecutor(max_workers=9)
def tunnel_check(timeout: float=3.0) -> bool:
    endpoints = State.probe_endpoints
    if not endpoints: return False
    if len(endpoints) == 1:
        host, port = endpoints[0]
        return bool(State.requests.get_if_connected(server=host, port=port, timeout=timeout))
    done = threading.Event()
    probe_state = {"ok": False, "rem": len(endpoints)}
    probe_lock = threading.Lock()
    def run_probe(host: str, port: int):
        hit = False
        try: hit = bool(State.requests.get_if_connected(server=host, port=port, timeout=timeout))
        except Exception: hit = False
        with probe_lock:
            if hit:
                probe_state["ok"] = True
                done.set()
            else:
                probe_state["rem"] -= 1
                if probe_state["rem"] <= 0: done.set()
    for host, port in endpoints: probe_executor.submit(run_probe, host, port)
    done.wait(timeout=float(timeout) + 0.25)
    return probe_state["ok"]
def wait_until_connected(max_wait: float=30.0) -> bool:
    deadline = time.monotonic() + max_wait
    while not tunnel_check(timeout=2.0):
        if State.stop_app or time.monotonic() > deadline: return False
        time.sleep(0.5)
    return True
def is_nord_dns_cache_host(host: str) -> bool:
    h = (host or "").strip().lower().rstrip(".")
    return h in ("api.nordvpn.com", "nordvpn.com", "downloads.nordcdn.com") or h.endswith(".nordvpn.com") or h.endswith(".nordcdn.com")
def is_valid_public_ip(ip_str: str) -> bool:
    try: ip = ipaddress.ip_address(str(ip_str).strip())
    except Exception: return False
    return bool(ip.is_global and not ip.is_private and not ip.is_loopback and not ip.is_link_local and not ip.is_multicast and not ip.is_reserved and not ip.is_unspecified)
def sort_family_ips(ips: list[str]) -> list[str]:
    v4 = []
    v6 = []
    for raw in ips:
        try: ip_obj = ipaddress.ip_address(raw)
        except Exception: continue
        if ip_obj.version == 4: v4.append(str(ip_obj))
        elif ip_obj.version == 6: v6.append(str(ip_obj))
    return v4 + v6
def load_dns_ip_cache(force: bool=False) -> dict:
    cache_path = os.path.join(State.app_data_path, "NordDNSCache.json")
    with State.dns_cache_lock:
        if State.dns_ip_cache["loaded"] and not force: return State.dns_ip_cache["hosts"]
        hosts = {}
        if os.path.exists(cache_path):
            try:
                with open(cache_path, "r", encoding="utf-8") as f: raw = json.load(f)
                src = raw.get("hosts") if isinstance(raw, dict) and isinstance(raw.get("hosts"), dict) else raw
                if isinstance(src, dict):
                    for k, v in src.items():
                        h = str(k or "").strip().lower().rstrip(".")
                        if not is_nord_dns_cache_host(h) or not isinstance(v, dict): continue
                        raw_ips = v.get("ips")
                        if not isinstance(raw_ips, list): continue
                        clean_ips = []
                        for ip_item in raw_ips:
                            ip_s = str(ip_item or "").strip()
                            if is_valid_public_ip(ip_s) and ip_s not in clean_ips: clean_ips.append(ip_s)
                            if len(clean_ips) >= 8: break
                        if clean_ips:
                            try: ts = float(v.get("updated_at") or 0.0)
                            except Exception: ts = 0.0
                            hosts[h] = {"ips": sort_family_ips(clean_ips)[:8], "updated_at": ts}
                        if len(hosts) >= 16: break
            except Exception: hosts = {}
        State.dns_ip_cache = {"loaded": True, "hosts": hosts}
        return State.dns_ip_cache["hosts"]
def get_cached_dns_ips(host: str) -> list[str]:
    h = (host or "").strip().lower().rstrip(".")
    if not is_nord_dns_cache_host(h): return []
    hosts = load_dns_ip_cache(force=False)
    entry = hosts.get(h)
    if not isinstance(entry, dict): return []
    return sort_family_ips([ip for ip in (entry.get("ips") or []) if is_valid_public_ip(ip)])
def record_cached_dns_ip(host: str, ip_str: str) -> bool:
    h = (host or "").strip().lower().rstrip(".")
    ip_val = str(ip_str or "").strip()
    if not is_nord_dns_cache_host(h) or not is_valid_public_ip(ip_val): return False
    load_dns_ip_cache(force=False)
    cache_path = os.path.join(State.app_data_path, "NordDNSCache.json")
    now = time.time()
    should_write = False
    snapshot = None
    with State.dns_cache_lock:
        hosts = State.dns_ip_cache["hosts"]
        cur = hosts.get(h) if isinstance(hosts.get(h), dict) else None
        prev_ips = list(cur.get("ips") or []) if cur else []
        prev_ts = float(cur.get("updated_at") or 0.0) if cur else 0.0
        new_ips = [ip_val] + [x for x in prev_ips if x != ip_val]
        new_ips = sort_family_ips(new_ips)[:8]
        if new_ips != prev_ips or (now - prev_ts) >= 300.0 or not os.path.exists(cache_path):
            hosts[h] = {"ips": new_ips, "updated_at": now}
            if len(hosts) > 16:
                oldest = sorted(hosts.keys(), key=lambda k: float(hosts[k].get("updated_at") or 0.0))
                for drop_k in oldest[:len(hosts) - 16]: hosts.pop(drop_k, None)
            snapshot = {"hosts": {k: {"ips": list(v["ips"]), "updated_at": v["updated_at"]} for k, v in hosts.items()}}
            should_write = True
    if should_write and snapshot is not None:
        try: State.write_json_atomic(cache_path, snapshot, indent=2)
        except Exception: pass
    return True
def clear_dns_ip_cache():
    cache_path = os.path.join(State.app_data_path, "NordDNSCache.json")
    with State.dns_cache_lock:
        State.dns_ip_cache = {"loaded": True, "hosts": {}}
        if os.path.exists(cache_path):
            try: os.remove(cache_path)
            except Exception: pass
def warm_single_nord_host(host: str, ssl_context):
    try:
        infos = socket.getaddrinfo(host, 443, 0, socket.SOCK_STREAM)
        raw_ips = []
        for _, _, _, _, sockaddr in infos:
            ip_s = str(sockaddr[0]).split("%", 1)[0]
            if is_valid_public_ip(ip_s) and ip_s not in raw_ips: raw_ips.append(ip_s)
        for ip_s in sort_family_ips(raw_ips):
            raw_sock, tls_sock = None, None
            try:
                raw_sock = socket.create_connection((ip_s, 443), timeout=4.0)
                tls_sock = ssl_context.wrap_socket(raw_sock, server_hostname=host)
                record_cached_dns_ip(host, ip_s)
                break
            except Exception: pass
            finally:
                if tls_sock is not None:
                    try: tls_sock.close()
                    except Exception: pass
                elif raw_sock is not None:
                    try: raw_sock.close()
                    except Exception: pass
    except Exception: pass
def warm_nord_dns_cache(hosts: tuple=("api.nordvpn.com", "nordvpn.com", "downloads.nordcdn.com")):
    if not State.check_dns_ip_cache_fallback(): return
    current_cache = load_dns_ip_cache(force=False)
    now = time.time()
    stale = []
    for host in hosts:
        h = str(host or "").strip().lower().rstrip(".")
        if not is_nord_dns_cache_host(h): continue
        entry = current_cache.get(h)
        if isinstance(entry, dict) and entry.get("ips") and (now - float(entry.get("updated_at") or 0.0)) < 86400.0: continue
        stale.append(h)
    if not stale: return
    ssl_context = getattr(State.requests, "_ssl_context", None) or ssl.create_default_context()
    if len(stale) == 1: warm_single_nord_host(stale[0], ssl_context); return
    with concurrent.futures.ThreadPoolExecutor(max_workers=min(4, len(stale))) as pool:
        futures = [pool.submit(warm_single_nord_host, h, ssl_context) for h in stale]
        for future in futures:
            try: future.result()
            except Exception: pass
class CachedDNSHTTPSConnection(http.client.HTTPSConnection):
    def connect(self):
        if self._tunnel_host or not is_nord_dns_cache_host(self.host) or not State.check_dns_ip_cache_fallback(): return super().connect()
        tried = set()
        last_err = None
        try:
            infos = socket.getaddrinfo(self.host, self.port, 0, socket.SOCK_STREAM)
            raw_ips = []
            for _, _, _, _, sockaddr in infos:
                ip_s = str(sockaddr[0]).split("%", 1)[0]
                if is_valid_public_ip(ip_s) and ip_s not in raw_ips: raw_ips.append(ip_s)
            live_ips = sort_family_ips(raw_ips)
        except Exception as e:
            live_ips = []
            last_err = e
        for ip in live_ips:
            tried.add(ip)
            raw_sock = None
            try:
                raw_sock = socket.create_connection((ip, self.port), self.timeout, self.source_address)
                self.sock = self._context.wrap_socket(raw_sock, server_hostname=self.host)
                record_cached_dns_ip(self.host, ip)
                return
            except Exception as e:
                last_err = e
                if raw_sock is not None:
                    try: raw_sock.close()
                    except Exception: pass
        for cached_ip in get_cached_dns_ips(self.host):
            if cached_ip in tried: continue
            raw_sock = None
            try:
                raw_sock = socket.create_connection((cached_ip, self.port), self.timeout, self.source_address)
                self.sock = self._context.wrap_socket(raw_sock, server_hostname=self.host)
                record_cached_dns_ip(self.host, cached_ip)
                State.warnMessage(f"DNS fallback: connected to {self.host} via cached IP {cached_ip}")
                return
            except Exception as e:
                last_err = e
                if raw_sock is not None:
                    try: raw_sock.close()
                    except Exception: pass
        if last_err is not None: raise last_err
        raise socket.gaierror(f"Unable to resolve {self.host}")
class CachedDNSHTTPSHandler(urllib.request.HTTPSHandler):
    handler_order = 100
    def https_open(self, req):
        ssl_context = getattr(State.requests, "_ssl_context", None) or self._context
        return self.do_open(CachedDNSHTTPSConnection, req, context=ssl_context)
def install_dns_cache_handler():
    if not any(isinstance(p, CachedDNSHTTPSHandler) for p in State.requests.opener_processors):
        State.requests.opener_processors.append(CachedDNSHTTPSHandler(context=getattr(State.requests, "_ssl_context", None)))
    State.requests._opener_cache.clear()
install_dns_cache_handler()
ca_block_re = re.compile(r"-----BEGIN CERTIFICATE-----.*?-----END CERTIFICATE-----", re.DOTALL)
ta_block_re = re.compile(r"-----BEGIN OpenVPN Static key V1-----.*?-----END OpenVPN Static key V1-----", re.DOTALL)
ca_line_re = re.compile(r"^[A-Za-z0-9+/=]{1,128}$")
ta_line_re = re.compile(r"^[0-9a-fA-F]{1,128}$")
def extract_openvpn_crypto_materials(raw_text: str) -> typing.Optional[dict]:
    if not isinstance(raw_text, str) or not raw_text: return None
    m_ca = ca_block_re.search(raw_text)
    m_ta = ta_block_re.search(raw_text)
    if not m_ca or not m_ta: return None
    ca_lines = [ln.strip() for ln in m_ca.group(0).replace("\r", "").split("\n") if ln.strip() and not ln.strip().startswith("<")]
    ta_lines = [ln.strip() for ln in m_ta.group(0).replace("\r", "").split("\n") if ln.strip() and not ln.strip().startswith("#") and not ln.strip().startswith("<")]
    if len(ca_lines) < 3 or ca_lines[0] != "-----BEGIN CERTIFICATE-----" or ca_lines[-1] != "-----END CERTIFICATE-----": return None
    if len(ta_lines) < 3 or ta_lines[0] != "-----BEGIN OpenVPN Static key V1-----" or ta_lines[-1] != "-----END OpenVPN Static key V1-----": return None
    if any(not ca_line_re.match(ln) for ln in ca_lines[1:-1]): return None
    if any(not ta_line_re.match(ln) for ln in ta_lines[1:-1]): return None
    return {"ca_pem": "\n".join(ca_lines), "tls_auth_pem": "\n".join(ta_lines)}
def fetch_openvpn_crypto_materials(hostname: str=None, force: bool=False) -> typing.Optional[dict]:
    cache_path = os.path.join(State.app_data_path, "NordOVPNCrypto.json")
    now = time.time()
    stale_fallback = None
    with State.ovpn_crypto_lock:
        if not State.cached_openvpn_crypto.get("loaded") and os.path.exists(cache_path):
            try:
                with open(cache_path, "r", encoding="utf-8") as f: raw = json.load(f)
                if isinstance(raw, dict) and raw.get("ca_pem") and raw.get("tls_auth_pem"):
                    parsed = extract_openvpn_crypto_materials(f"{raw['ca_pem']}\n{raw['tls_auth_pem']}")
                    if parsed: State.cached_openvpn_crypto = {"loaded": True, "ca_pem": parsed["ca_pem"], "tls_auth_pem": parsed["tls_auth_pem"], "updated_at": float(raw.get("updated_at") or 0.0)}
            except Exception: pass
        cur = State.cached_openvpn_crypto
        if cur.get("ca_pem") and cur.get("tls_auth_pem"):
            stale_fallback = {"ca_pem": cur["ca_pem"], "tls_auth_pem": cur["tls_auth_pem"]}
            if not force and (now - float(cur.get("updated_at") or 0.0)) < (7 * 86400): return stale_fallback
    urls = ["https://downloads.nordcdn.com/configs/templates/v2/ovpn/1.0/template.xslt"]
    if isinstance(hostname, str) and re.match(r"^[a-z0-9.-]+\.nordvpn\.com$", hostname.strip().lower()):
        urls.append(f"https://downloads.nordcdn.com/configs/files/ovpn_tcp/servers/{hostname.strip().lower()}.tcp.ovpn")
    for src_url in urls:
        try:
            resp = State.requests.get(src_url, timeout=12)
            if resp.ok and resp.text:
                parsed = extract_openvpn_crypto_materials(resp.text)
                if parsed:
                    with State.ovpn_crypto_lock:
                        State.cached_openvpn_crypto = {"loaded": True, "ca_pem": parsed["ca_pem"], "tls_auth_pem": parsed["tls_auth_pem"], "updated_at": now}
                        try: State.write_json_atomic(cache_path, {"ca_pem": parsed["ca_pem"], "tls_auth_pem": parsed["tls_auth_pem"], "updated_at": now})
                        except Exception: pass
                    return parsed
        except Exception: pass
    return stale_fallback
