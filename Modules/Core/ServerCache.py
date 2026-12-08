"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import sys
import json
import zlib
import time
import array
import bisect
import struct
import typing
import threading
import ipaddress
import concurrent.futures
from Modules.Core import State
from Modules.Network import Networking

# Runtime
specialty_group_ids = (1, 3, 9, 17)
def get_server_location(server: dict) -> tuple[str, str]:
    if not isinstance(server, dict): return "", ""
    locs = server.get("locations")
    loc = locs[0] if isinstance(locs, list) and locs and isinstance(locs[0], dict) else {}
    country_obj = loc.get("country") if isinstance(loc.get("country"), dict) else {}
    city_obj = country_obj.get("city") if isinstance(country_obj.get("city"), dict) else {}
    country_name = country_obj.get("name") or ""
    city_name = city_obj.get("name") or country_name
    return country_name, city_name
def get_wireguard_public_key(server: dict) -> typing.Optional[str]:
    if not isinstance(server, dict): return None
    for m in (server.get("technologies") or []):
        if not isinstance(m, dict) or m.get("id") != 35: continue
        pivot = m.get("pivot")
        if isinstance(pivot, dict) and (pivot.get("status") or "online") != "online": return None
        meta = m.get("metadata")
        if not isinstance(meta, list): return None
        for item in meta:
            if isinstance(item, dict) and item.get("name") == "public_key" and item.get("value"): return item.get("value")
        for item in meta:
            if isinstance(item, dict) and item.get("value"): return item.get("value")
    return None
def get_openvpn_transports(server: dict) -> tuple[bool, bool]:
    if not isinstance(server, dict): return False, False
    has_tcp = False
    has_udp = False
    for m in (server.get("technologies") or []):
        if not isinstance(m, dict): continue
        pivot = m.get("pivot")
        if isinstance(pivot, dict) and (pivot.get("status") or "online") != "online": continue
        tid = m.get("id")
        if tid in (5, 17, 45): has_tcp = True
        elif tid in (3, 15, 42): has_udp = True
    return has_tcp, has_udp
def server_supports_openvpn(server: dict) -> bool: return any(get_openvpn_transports(server))
def server_is_obfuscated(server: dict) -> bool: return server_has_group_id(server, 17)
def server_supports_protocol(server: dict, protocol: str="auto") -> bool:
    p = (protocol or "auto").lower()
    if p == "wireguard": return bool(get_wireguard_public_key(server)) or (server_is_obfuscated(server) and server_supports_openvpn(server))
    if p == "openvpn": return server_supports_openvpn(server)
    if p == "openvpn_tcp": return get_openvpn_transports(server)[0]
    if p == "openvpn_udp": return get_openvpn_transports(server)[1]
    return bool(get_wireguard_public_key(server)) or server_supports_openvpn(server)
def server_has_group_id(server: dict, group_id: typing.Optional[int]) -> bool:
    if group_id is None: return True
    if not isinstance(server, dict): return False
    return any(isinstance(g, dict) and g.get("id") == group_id for g in (server.get("groups") or []))
def get_group_query_filter(group_key: str=None) -> str:
    key = group_key if group_key is not None else (State.config_data.get("server_group") or "all")
    gid = State.nord_server_groups.get(key, (None, None))[1]
    return f"&filters[servers_groups]={gid}" if gid is not None else ""
group_presence_cache = {"raw_ref": None, "key": None, "gids": set()}
def unload_server_cache():
    State.server_cache_mem["servers"] = []
    State.server_cache_mem["mtime"] = 0.0
def save_group_presence(raw_servers: list, server_cache_path: str) -> set:
    present = set()
    for s in (raw_servers or []):
        if not isinstance(s, dict) or s.get("status") != "online": continue
        for g in (s.get("groups") or []):
            if isinstance(g, dict) and g.get("id") is not None: present.add(g["id"])
    try:
        file_stat = os.stat(server_cache_path)
        meta_path = os.path.join(State.app_data_path, "NordGroupPresence.json")
        presence_meta = {"cache_mtime": file_stat.st_mtime, "cache_size": file_stat.st_size, "gids": sorted(present)}
        State.write_json_atomic(meta_path, presence_meta)
        try: aux_json_cache[meta_path] = (os.path.getmtime(meta_path), presence_meta)
        except Exception: aux_json_cache.pop(meta_path, None)
        group_presence_cache.update({"raw_ref": None, "key": (file_stat.st_mtime, file_stat.st_size), "gids": present})
    except Exception: group_presence_cache.update({"raw_ref": raw_servers, "key": None, "gids": present})
    return present
def group_has_servers(group_key: str) -> bool:
    if group_key == "all": return True
    gid = State.nord_server_groups.get(group_key, (None, None))[1]
    if gid is None: return True
    cache_path = os.path.join(State.app_data_path, "NordServerCache.json")
    if not State.server_cache_mem["servers"]:
        if not os.path.exists(cache_path): return group_key != "obfuscated"
        try:
            file_stat = os.stat(cache_path)
            sig = (file_stat.st_mtime, file_stat.st_size)
            if group_presence_cache["key"] == sig: return gid in group_presence_cache["gids"]
            presence_meta = load_cached_json_file("NordGroupPresence.json", dict)
            if isinstance(presence_meta, dict) and presence_meta.get("cache_size") == file_stat.st_size and abs(float(presence_meta.get("cache_mtime") or 0.0) - file_stat.st_mtime) < 0.01 and isinstance(presence_meta.get("gids"), list):
                present = set(presence_meta["gids"])
                group_presence_cache.update({"raw_ref": None, "key": sig, "gids": present})
                return gid in present
        except Exception: pass
    servers = load_cached_servers()
    if not servers: return group_key != "obfuscated"
    ckey = (len(servers), State.server_cache_mem.get("mtime"))
    if servers is not group_presence_cache["raw_ref"] or group_presence_cache["key"] != ckey:
        present = save_group_presence(servers, cache_path) if os.path.exists(cache_path) else set()
        if not present:
            for s in servers:
                if not isinstance(s, dict) or s.get("status") != "online": continue
                for g in (s.get("groups") or []):
                    if isinstance(g, dict) and g.get("id") is not None: present.add(g["id"])
        group_presence_cache.update({"raw_ref": servers, "key": ckey, "gids": present})
    return gid in group_presence_cache["gids"]
def cache_has_specialty_servers(servers: list) -> bool:
    for s in (servers or []):
        if isinstance(s, dict) and any(isinstance(g, dict) and g.get("id") in specialty_group_ids for g in (s.get("groups") or [])): return True
    return False
def trim_optimized_servers(raw_all_servers: list, limit: int=500) -> list:
    kept, seen, rest = [], set(), []
    for s in (raw_all_servers or []):
        if not isinstance(s, dict): continue
        sid = s.get("id")
        is_spec = any(isinstance(g, dict) and g.get("id") in specialty_group_ids for g in (s.get("groups") or []))
        if is_spec:
            if sid is not None and sid in seen: continue
            if sid is not None: seen.add(sid)
            kept.append(s)
        else: rest.append(s)
    added_rest = 0
    for s in rest:
        if added_rest >= limit: break
        sid = s.get("id")
        if sid is not None and sid in seen: continue
        if sid is not None: seen.add(sid)
        kept.append(s)
        added_rest += 1
    return kept
def lookup_asn_index_ip(ip: str) -> str:
    try:
        if not State.cached_asn_data["loaded"] or not ip: return ""
        try: ip_int = State.ipv4_to_int(ip)
        except Exception: ip_int = int(ipaddress.ip_address(ip))
        i = bisect.bisect_right(State.cached_asn_data["starts"], ip_int) - 1
        if i >= 0 and ip_int <= State.cached_asn_data["ends"][i]: return State.cached_asn_data["unique_names"][State.cached_asn_data["name_ids"][i]]
    except Exception: pass
    return ""
def load_server_asn_map():
    map_path = os.path.join(State.app_data_path, "NordServerASNMap.json")
    if os.path.exists(map_path):
        try:
            with open(map_path, "r", encoding="utf-8") as f: data = json.load(f)
            if isinstance(data, dict): State.server_asn_map.clear(); State.server_asn_map.update(data)
        except Exception: pass
    State.server_asn_map_loaded = True
def unload_asn_index():
    with State.asn_lock:
        State.cached_asn_data["starts"] = array.array("I")
        State.cached_asn_data["ends"] = array.array("I")
        State.cached_asn_data["name_ids"] = array.array("I")
        State.cached_asn_data["unique_names"] = []
        State.cached_asn_data["loaded"] = False
def premap_server_asns(servers: list=None, force: bool=False, unload_after: bool=True):
    if not State.server_asn_map_loaded: load_server_asn_map()
    server_list = servers if servers is not None else load_cached_servers()
    station_ips = {s.get("station") for s in server_list if isinstance(s, dict) and isinstance(s.get("station"), str) and "." in s.get("station")}
    if not station_ips: return
    missing = any(ip not in State.server_asn_map for ip in station_ips)
    if force or missing:
        ensure_asn_loaded(force=force)
        if State.cached_asn_data["loaded"]:
            updated = {ip: lookup_asn_index_ip(ip) for ip in sorted(station_ips)}
            State.server_asn_map.clear()
            State.server_asn_map.update(updated)
            State.server_asn_map_loaded = True
            try: State.write_json_atomic(os.path.join(State.app_data_path, "NordServerASNMap.json"), State.server_asn_map)
            except Exception: pass
    if unload_after: unload_asn_index()
def get_asn_name_from_ip(ip: str) -> typing.Union[str, None]:
    if not ip: return None
    if not State.server_asn_map_loaded: load_server_asn_map()
    if ip in State.server_asn_map:
        val = State.server_asn_map[ip]
        return val if val else None
    if not State.cached_asn_data["loaded"]: ensure_asn_loaded(force=False)
    if not State.cached_asn_data["loaded"]: return None
    val = lookup_asn_index_ip(ip)
    State.server_asn_map[ip] = val
    return val if val else None
def flatten_asn_intervals(raw_ranges: list[tuple[int, int, str]]) -> tuple[list[int], list[int], list[str]]:
    if not raw_ranges: return [], [], []
    raw_ranges.sort(key=lambda x: (x[0], -(x[1] - x[0])))
    starts, ends, names = [], [], []
    stack = []
    pos = 0
    for s, e, name in raw_ranges:
        while stack and stack[-1][0] < s:
            top_end, top_name = stack.pop()
            if pos <= top_end:
                starts.append(pos)
                ends.append(top_end)
                names.append(top_name)
                pos = top_end + 1
        if stack and pos < s:
            starts.append(pos)
            ends.append(s - 1)
            names.append(stack[-1][1])
        pos = max(pos, s)
        stack.append((e, name))
    while stack:
        top_end, top_name = stack.pop()
        if pos <= top_end:
            starts.append(pos)
            ends.append(top_end)
            names.append(top_name)
            pos = top_end + 1
    return starts, ends, names
def compile_asn_to_index(starts: list[int], ends: list[int], names: list[str], idx_path: str) -> bool:
    count = len(starts)
    if count < 1000: return False
    unique_names = []
    name_to_id = {}
    id_list = []
    for n in names:
        nid = name_to_id.get(n)
        if nid is None:
            nid = len(unique_names)
            name_to_id[n] = nid
            unique_names.append(n)
        id_list.append(nid)
    starts_arr = array.array("I", starts)
    ends_arr = array.array("I", ends)
    ids_arr = array.array("I", id_list)
    names_blob = "\n".join(unique_names).encode("utf-8")
    header = struct.pack("<4sII", b"NWC1", count, len(names_blob))
    w_starts, w_ends, w_ids = starts_arr, ends_arr, ids_arr
    if sys.byteorder != "little":
        w_starts = array.array("I", starts_arr); w_starts.byteswap()
        w_ends = array.array("I", ends_arr); w_ends.byteswap()
        w_ids = array.array("I", ids_arr); w_ids.byteswap()
    tmp_path = f"{idx_path}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        with open(tmp_path, "wb") as f:
            f.write(header)
            f.write(names_blob)
            f.write(w_starts.tobytes())
            f.write(w_ends.tobytes())
            f.write(w_ids.tobytes())
        os.replace(tmp_path, idx_path)
    finally:
        if os.path.exists(tmp_path):
            try: os.remove(tmp_path)
            except Exception: pass
    State.cached_asn_data["starts"] = starts_arr
    State.cached_asn_data["ends"] = ends_arr
    State.cached_asn_data["name_ids"] = ids_arr
    State.cached_asn_data["unique_names"] = unique_names
    State.cached_asn_data["loaded"] = True
    return True
def load_asn_index(idx_path: str) -> bool:
    try:
        with open(idx_path, "rb") as f: data = f.read()
        if len(data) < 12: return False
        magic, count, names_len = struct.unpack("<4sII", data[:12])
        if magic != b"NWC1" or count < 1000 or len(data) != 12 + names_len + (count * 12): return False
        pos = 12
        unique_names = data[pos:pos + names_len].decode("utf-8").split("\n")
        pos += names_len
        arr_bytes = count * 4
        starts_arr = array.array("I"); starts_arr.frombytes(data[pos:pos + arr_bytes]); pos += arr_bytes
        ends_arr = array.array("I"); ends_arr.frombytes(data[pos:pos + arr_bytes]); pos += arr_bytes
        ids_arr = array.array("I"); ids_arr.frombytes(data[pos:pos + arr_bytes])
        if sys.byteorder != "little":
            starts_arr.byteswap(); ends_arr.byteswap(); ids_arr.byteswap()
        State.cached_asn_data["starts"] = starts_arr
        State.cached_asn_data["ends"] = ends_arr
        State.cached_asn_data["name_ids"] = ids_arr
        State.cached_asn_data["unique_names"] = unique_names
        State.cached_asn_data["loaded"] = True
        return True
    except Exception: return False
def ensure_asn_loaded(force: bool=False):
    with State.asn_lock:
        if State.cached_asn_data["loaded"] and not force: return
        idx_path = os.path.join(State.app_data_path, "asn-ipv4.idx")
        for stale_name in ("ip2asn-v4.tsv.gz", "NordASNCache.json", "asn-ipv4.db"):
            stale_path = os.path.join(State.app_data_path, stale_name)
            if os.path.exists(stale_path):
                try: os.remove(stale_path)
                except Exception: pass
        is_fresh = False
        if not force and os.path.exists(idx_path):
            try: is_fresh = (time.time() - os.path.getmtime(idx_path)) <= (7 * 86400)
            except Exception: is_fresh = False
            if is_fresh:
                if load_asn_index(idx_path): return
                try: os.remove(idx_path)
                except Exception: pass
        if Networking.tunnel_check(timeout=2.5):
            asn_sources = (
                "https://github.com/sapics/ip-location-db/releases/download/latest/dbip-asn-ipv4.csv",
                "https://iptoasn.com/data/ip2asn-v4.tsv.gz"
            )
            dl_headers = {"Accept-Encoding": "identity", "User-Agent": f"NordWireConnect/{State.version}"}
            for src in asn_sources:
                tmp_path = f"{idx_path}.{os.getpid()}.dl"
                try:
                    dl = State.requests.download(src, tmp_path, headers=dl_headers, timeout=25)
                    if dl and dl.ok and str(getattr(dl, "url", "") or "").lower().startswith("https://") and os.path.exists(tmp_path) and (100000 < os.path.getsize(tmp_path) <= 52428800):
                        all_asns = State.system_class.unarchive_asn_database(tmp_path)
                        raw_ranges = []
                        for d in all_asns:
                            try:
                                s_int, e_int = State.ipv4_to_int(d["s_ip"]), State.ipv4_to_int(d["e_ip"])
                                asn_name = d.get("asn_name")
                                if asn_name and s_int <= e_int: raw_ranges.append((s_int, e_int, asn_name))
                            except Exception: continue
                        if len(raw_ranges) >= 1000:
                            starts, ends, names = flatten_asn_intervals(raw_ranges)
                            if compile_asn_to_index(starts, ends, names, idx_path): return
                except Exception as e: State.warnMessage(f"Unable to load ASN database from {src}: {e}")
                finally:
                    if os.path.exists(tmp_path):
                        try: os.remove(tmp_path)
                        except Exception: pass
        if os.path.exists(idx_path) and load_asn_index(idx_path): return
        State.warnMessage("Unable to load ASN database; servers may show Unknown ASN.")
def run_cache(force: bool=False):
    if not State.cache_lock.acquire(blocking=False): return
    try:
        server_cache_path = os.path.join(State.app_data_path, "NordServerCache.json")
        country_cache_path = os.path.join(State.app_data_path, "NordCountryCache.json")
        city_cache_path = os.path.join(State.app_data_path, "NordCityCache.json")
        id_cache_path = os.path.join(State.app_data_path, "NordServerIDCache.json")
        if not force and all(os.path.exists(p) for p in (server_cache_path, country_cache_path, city_cache_path, id_cache_path)):
            try:
                file_stat = os.stat(server_cache_path)
                if (time.time() - file_stat.st_mtime) < 900:
                    presence_meta = load_cached_json_file("NordGroupPresence.json", dict)
                    if isinstance(presence_meta, dict) and presence_meta.get("cache_size") == file_stat.st_size and abs(float(presence_meta.get("cache_mtime") or 0.0) - file_stat.st_mtime) < 0.01 and isinstance(presence_meta.get("gids"), list):
                        has_spec = any(gid in specialty_group_ids for gid in presence_meta["gids"])
                    else:
                        has_spec = cache_has_specialty_servers(load_cached_servers())
                        unload_server_cache()
                    if has_spec:
                        if State.check_asn_server_list(): premap_server_asns(unload_after=True)
                        return
            except Exception: pass
        if not force:
            conn_deadline = time.monotonic() + 25.0
            while (State.session_data.get("connection_text") or "").startswith("Connecting"):
                if State.stop_app or time.monotonic() > conn_deadline: return
                time.sleep(0.3)
        State.mainMessage("Updating server cache..")
        wait_deadline = time.monotonic() + 15.0
        while not Networking.tunnel_check(timeout=1.5):
            if State.stop_app or time.monotonic() > wait_deadline: return
            time.sleep(0.5)
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
            servers_future = pool.submit(State.requests.get, f"https://api.nordvpn.com/v1/servers?limit=1073741824{State.server_filter}", timeout=25)
            countries_future = pool.submit(State.requests.get, "https://api.nordvpn.com/v1/countries", timeout=15)
            all_servers = servers_future.result()
            all_countries_resp = countries_future.result()
        raw_all_servers = all_servers.json if (all_servers.ok and isinstance(all_servers.json, list)) else []
        if not raw_all_servers:
            all_servers = State.requests.get(f"https://api.nordvpn.com/v1/servers/recommendations?{State.server_filter}{Networking.get_coordinates_query()}&limit=10000", timeout=20)
            raw_all_servers = all_servers.json if (all_servers.ok and isinstance(all_servers.json, list)) else []
        raw_servers = (trim_optimized_servers(raw_all_servers, 500) if State.config_data.get("optimize_server_list", False) else raw_all_servers)
        if not raw_all_servers or not raw_servers:
            State.mainMessage("Unable to get current servers from NordVPN API. Depending on stored cache.")
            return
        all_cities = {}
        all_countries = all_countries_resp.json if (all_countries_resp.ok and isinstance(all_countries_resp.json, list)) else []
        all_servers_by_id = {}
        if not all_countries:
            State.mainMessage("Unable to get current list of Countries from NordVPN API. Depending on stored cache.")
            if os.path.exists(country_cache_path):
                with open(country_cache_path, "r", encoding="utf-8") as f: all_countries = json.load(f)
            else: return
        for s in raw_all_servers:
            if not isinstance(s, dict): continue
            for l in (s.get("locations") or []):
                country = l.get("country") if isinstance(l, dict) else None
                c = country.get("city") if isinstance(country, dict) else None
                if isinstance(c, dict) and "id" in c and "name" in c: all_cities[c["id"]] = c["name"]
            if "id" in s and isinstance(s.get("name"), str): all_servers_by_id[s["name"].replace(" ", "").replace("#", "")] = s["id"]
        if not all_cities:
            for country in all_countries:
                if not isinstance(country, dict): continue
                for c in (country.get("cities") or []):
                    if isinstance(c, dict) and "id" in c and "name" in c: all_cities[c["id"]] = c["name"]
        all_cities_list = [{"id": i, "name": n} for i, n in all_cities.items()]
        State.write_json_atomic(server_cache_path, raw_servers)
        save_group_presence(raw_servers, server_cache_path)
        State.write_json_atomic(country_cache_path, all_countries)
        State.write_json_atomic(city_cache_path, all_cities_list)
        State.write_json_atomic(id_cache_path, all_servers_by_id)
        for cache_item_path, cache_obj in ((country_cache_path, all_countries), (city_cache_path, all_cities_list), (id_cache_path, all_servers_by_id)):
            try: aux_json_cache[cache_item_path] = (os.path.getmtime(cache_item_path), cache_obj)
            except Exception: aux_json_cache.pop(cache_item_path, None)
        if State.check_asn_server_list(): premap_server_asns(raw_servers, force=force, unload_after=True)
        unload_server_cache()
        State.mainMessage("Server cache updated successfully.")
    finally: State.cache_lock.release()
def get_if_virtual_location(server: dict) -> bool:
    if not isinstance(server, dict): return False
    for spec in (server.get("specifications") or []):
        if isinstance(spec, dict) and spec.get("identifier") == "virtual_location":
            for val in (spec.get("values") or []):
                if isinstance(val, dict) and val.get("value") == "true": return True
    return False
def add_server_to_history(info: dict):
    if not isinstance(State.config_data.get("server_history"), list): State.config_data["server_history"] = []
    if not State.check_track_servers(): return
    history = State.config_data["server_history"]
    history.insert(0, info)
    if len(history) > 25: history = history[:25]
    State.config_data["server_history"] = history
    State.save_configuration()
aux_json_cache = {}
def load_cached_json_file(filename: str, expected_type):
    path = os.path.join(State.app_data_path, filename)
    if not os.path.exists(path):
        aux_json_cache.pop(path, None)
        return None
    try:
        mtime = os.path.getmtime(path)
        entry = aux_json_cache.get(path)
        if entry and entry[0] == mtime and isinstance(entry[1], expected_type): return entry[1]
        with open(path, "r", encoding="utf-8") as f: data = json.load(f)
        if isinstance(data, expected_type):
            aux_json_cache[path] = (mtime, data)
            return data
    except Exception: pass
    return None
def load_cached_countries() -> list: return load_cached_json_file("NordCountryCache.json", list) or []
def load_cached_cities() -> list: return load_cached_json_file("NordCityCache.json", list) or []
def load_cached_server_ids() -> dict: return load_cached_json_file("NordServerIDCache.json", dict) or {}
def load_cached_servers() -> list:
    cache_path = os.path.join(State.app_data_path, "NordServerCache.json")
    if os.path.exists(cache_path):
        try:
            mtime = os.path.getmtime(cache_path)
            if State.server_cache_mem["servers"] and State.server_cache_mem["mtime"] == mtime: return State.server_cache_mem["servers"]
            with open(cache_path, "r", encoding="utf-8") as f: data = json.load(f)
            if isinstance(data, list):
                State.server_cache_mem["mtime"] = mtime
                State.server_cache_mem["servers"] = data
                return data
        except Exception: pass
    return []
