"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import time
import typing
from Modules.Network import Networking
from Modules.Core import State, ServerCache

# Runtime
plan_refresh_interval = 12 * 3600
plan_retry_cooldown = 900
last_plan_attempt = 0.0
def get_latest_version() -> typing.Union[dict, None]:
    try:
        if Networking.tunnel_check(timeout=1):
            latest_version = State.requests.get("https://raw.githubusercontent.com/EfazDev/nordwireconnect/refs/heads/main/Version.json")
            if latest_version.ok and isinstance(latest_version.json, dict):
                res = latest_version.json
                for v in (res.get("versions") or []):
                    if isinstance(v, dict) and v.get("version") and v.get("beta", False) == State.config_data.get("beta_updates", False): return v
    except Exception as e: State.errorMessage(f"Error while trying to check for updates: {State.trace(e)}")
def get_latest_wireguard_version() -> dict:
    try:
        if Networking.tunnel_check(timeout=1):
            latest_version = State.requests.get("https://build.wireguard.com/distros.json")
            if latest_version.ok and isinstance(latest_version.json, dict):
                res = latest_version.json
                return State.system_class.format_for_latest_wireguard(res)
    except Exception as e: State.errorMessage(f"Error while trying to check for updates: {State.trace(e)}")
def get_current_wireguard_version() -> typing.Union[str, None]: return State.system_class.get_current_wireguard_version()
def get_latest_openvpn_version() -> typing.Optional[dict]:
    try:
        if Networking.tunnel_check(timeout=1):
            resp = State.requests.get(getattr(State.system_class, "openvpn_downloads_url", "https://openvpn.net/community-downloads/"), timeout=15)
            if resp.ok and resp.text: return State.system_class.format_for_latest_openvpn(resp.text)
    except Exception as e: State.errorMessage(f"Error while trying to check for OpenVPN updates: {State.trace(e)}")
    return None
def get_current_openvpn_version() -> typing.Union[str, None]: return State.system_class.get_current_openvpn_version()
def get_openvpn_credentials() -> tuple[str, str]:
    enc_u = State.config_data.get("openvpn_username") or ""
    enc_p = State.config_data.get("openvpn_password") or ""
    if (not enc_u or not enc_p) and State.config_data.get("access_token"):
        try:
            fetch_and_cache_credentials(State.decode_data("access_token", State.config_data["access_token"]))
            enc_u = State.config_data.get("openvpn_username") or ""
            enc_p = State.config_data.get("openvpn_password") or ""
        except Exception: pass
    if not enc_u or not enc_p: return "", ""
    try: return State.decode_data("openvpn_username", enc_u), State.decode_data("openvpn_password", enc_p)
    except Exception: return "", ""
def auto_check_for_updates():
    if (State.session_data.get("connection_text") or "").startswith("Connecting"):
        while (State.session_data.get("connection_text") or "").startswith("Connecting"): time.sleep(0.2)
    Networking.wait_until_connected()
    latest_version = get_latest_version()
    if isinstance(latest_version, dict) and latest_version.get("version") and State.is_newer_version(latest_version["version"], State.version): 
        State.notification("Update Available!", f"NordWireConnect v{latest_version['version']} is now available for download!")
    def wireguard_update():
        latest_wireguard_version = get_latest_wireguard_version()
        current_wireguard_version = get_current_wireguard_version()
        if not isinstance(latest_wireguard_version, dict) or not latest_wireguard_version.get("version"): return
        if not current_wireguard_version: return
        if State.is_newer_version(latest_wireguard_version["version"], current_wireguard_version): 
            State.notification("Wireguard Update Available!", f"Wireguard v{latest_wireguard_version['version']} is now available for download! It is suggested to update for security.")
    wireguard_update()
    def openvpn_update():
        cur_ovpn = get_current_openvpn_version()
        if not cur_ovpn: return
        latest_ovpn = get_latest_openvpn_version()
        if isinstance(latest_ovpn, dict) and latest_ovpn.get("version") and State.is_newer_version(latest_ovpn["version"], cur_ovpn):
            State.notification("OpenVPN Update Available!", f"OpenVPN v{latest_ovpn['version']} is now available for download!")
    openvpn_update()
def empty_dedicated_ip() -> dict: return {"active": False, "expiry": "0000-00-00 00:00:00", "server_ids": [], "servers": []}
def empty_dedicated_servers() -> dict: return {"active": False, "expiry": "0000-00-00 00:00:00"}
def resolve_dedicated_ip_servers(server_ids: list, allow_network: bool=True) -> list[dict]:
    clean_ids = []
    for raw_id in (server_ids or []):
        if isinstance(raw_id, int) and not isinstance(raw_id, bool) and raw_id > 0 and raw_id not in clean_ids: clean_ids.append(raw_id)
    if not clean_ids: return []
    cached_by_id = {s.get("id"): s for s in ServerCache.load_cached_servers() if isinstance(s, dict) and s.get("id") is not None}
    results = []
    for server_id in clean_ids:
        server = cached_by_id.get(server_id)
        if server is None and allow_network:
            try:
                resp = State.requests.get(f"https://api.nordvpn.com/v1/servers?{State.server_filter}&filters[servers.id]={server_id}&limit=1", timeout=6)
                if getattr(resp, "ok", False) and isinstance(getattr(resp, "json", None), list) and resp.json and isinstance(resp.json[0], dict): server = resp.json[0]
            except Exception: server = None
        if isinstance(server, dict):
            country, city = ServerCache.get_server_location(server)
            results.append({"id": server_id, "name": server.get("name") or f"Server #{server_id}", "hostname": server.get("hostname") or "", "ip": server.get("station") or "", "country": country, "city": city})
        else: results.append({"id": server_id, "name": f"Server #{server_id}", "hostname": "", "ip": "", "country": "", "city": ""})
    return results
def parse_user_services(services_json: list, allow_network: bool=True) -> dict:
    now_utc = State.get_current_time()
    has_vpn, vpn_dt, vpn_raw = False, None, "0000-00-00 00:00:00"
    dip_dt, dip_raw, dip_active = None, "0000-00-00 00:00:00", False
    dip_active_ids, dip_all_ids = [], []
    ds_dt, ds_raw, ds_active = None, "0000-00-00 00:00:00", False
    merged_services = {}
    id_fallback = {1: "vpn", 11: "dedicated_ip", 33: "dedicated_servers"}
    for entry in (services_json or []):
        if not isinstance(entry, dict): continue
        service = entry.get("service") if isinstance(entry.get("service"), dict) else {}
        service_id = service.get("id") if isinstance(service.get("id"), int) and not isinstance(service.get("id"), bool) else None
        ident = str(service.get("identifier") or "").strip().lower()
        if not ident and service_id in id_fallback: ident = id_fallback[service_id]
        service_name = str(service.get("name") or "").strip() or (ident.replace("_", " ").title() if ident else "Unknown Plan")
        raw_expiry = entry.get("expires_at") or "0000-00-00 00:00:00"
        exp_dt = State.convert_nordtime_to_datetime(raw_expiry)
        is_active = bool(exp_dt and exp_dt > now_utc)
        details = entry.get("details") if isinstance(entry.get("details"), dict) else {}
        entry_server_ids = []
        for item in (details.get("servers") or []):
            if isinstance(item, dict) and isinstance(item.get("id"), int) and not isinstance(item.get("id"), bool) and item["id"] > 0 and item["id"] not in entry_server_ids: entry_server_ids.append(item["id"])
        if ident == "vpn" or service_id == 1:
            has_vpn = True
            if exp_dt and (vpn_dt is None or exp_dt > vpn_dt): vpn_dt, vpn_raw = exp_dt, raw_expiry
        elif ident == "dedicated_ip" or service_id == 11:
            if exp_dt and (dip_dt is None or exp_dt > dip_dt): dip_dt, dip_raw = exp_dt, raw_expiry
            if is_active:
                dip_active = True
                for x in entry_server_ids:
                    if x not in dip_active_ids: dip_active_ids.append(x)
            for x in entry_server_ids:
                if x not in dip_all_ids: dip_all_ids.append(x)
        elif ident == "dedicated_servers" or service_id == 33:
            if exp_dt and (ds_dt is None or exp_dt > ds_dt): ds_dt, ds_raw = exp_dt, raw_expiry
            if is_active: ds_active = True
        merge_key = ident or service_name.lower()
        current_service = merged_services.get(merge_key)
        if current_service is None:
            merged_services[merge_key] = {"id": service_id, "identifier": ident, "name": service_name, "active": is_active, "expiry": raw_expiry, "server_ids": list(entry_server_ids), "_dt": exp_dt}
        else:
            if current_service["id"] is None and service_id is not None: current_service["id"] = service_id
            if is_active: current_service["active"] = True
            if exp_dt and (current_service["_dt"] is None or exp_dt > current_service["_dt"]): current_service["_dt"], current_service["expiry"] = exp_dt, raw_expiry
            for x in entry_server_ids:
                if x not in current_service["server_ids"]: current_service["server_ids"].append(x)
    dip_server_ids = dip_active_ids if dip_active_ids else dip_all_ids
    dip_servers = resolve_dedicated_ip_servers(dip_server_ids, allow_network=allow_network)
    services_list = [{k: v for k, v in item.items() if k != "_dt"} for item in merged_services.values()]
    return {
        "has_vpn": has_vpn,
        "vpn_active": bool(vpn_dt and vpn_dt > now_utc),
        "vpn_dt": vpn_dt,
        "vpn_expiry": vpn_raw,
        "dedicated_ip": {"active": dip_active, "expiry": dip_raw, "server_ids": dip_server_ids, "servers": dip_servers},
        "dedicated_servers": {"active": ds_active, "expiry": ds_raw},
        "services": services_list
    }
def get_dedicated_ip_server_ids() -> list[int]:
    plan_data = State.config_data.get("plan_renewal_data")
    if not isinstance(plan_data, dict): return []
    dedicated_ip = plan_data.get("dedicated_ip")
    results = []
    if isinstance(dedicated_ip, dict) and dedicated_ip.get("active"):
        for x in (dedicated_ip.get("server_ids") or []):
            if isinstance(x, int) and not isinstance(x, bool) and x > 0 and x not in results: results.append(x)
        if results: return results
    for service in (plan_data.get("services") or []):
        if isinstance(service, dict) and (service.get("identifier") == "dedicated_ip" or service.get("id") == 11) and service.get("active"):
            for x in (service.get("server_ids") or []):
                if isinstance(x, int) and not isinstance(x, bool) and x > 0 and x not in results: results.append(x)
    return results
def get_vpn_renewal_data(quiet: bool=False) -> dict:
    try:
        if not State.config_data.get("access_token", ""): return {"ok": True, "active": False, "expires_at": None, "raw_expiry": "0000-00-00 00:00:00", "dedicated_ip": empty_dedicated_ip(), "dedicated_servers": empty_dedicated_servers(), "services": []}
        if Networking.tunnel_check(timeout=1):
            decrypted_token = State.decode_data("access_token", State.config_data.get("access_token", ""))
            service_data = State.requests.get("https://api.nordvpn.com/v1/users/services", auth=["token", decrypted_token], timeout=12, follow_redirects=False)
            if service_data.ok and isinstance(service_data.json, list):
                parsed = parse_user_services(service_data.json, allow_network=True)
                return {
                    "ok": True,
                    "active": parsed["vpn_active"],
                    "expires_at": parsed["vpn_dt"],
                    "raw_expiry": parsed["vpn_expiry"],
                    "dedicated_ip": parsed["dedicated_ip"],
                    "dedicated_servers": parsed["dedicated_servers"],
                    "services": parsed["services"]
                }
    except Exception as e:
        if not quiet: State.errorMessage(f"Unable to get VPN plan renewal data: {State.trace(e)}")
    return {"ok": False, "active": False, "expires_at": None, "raw_expiry": "0000-00-00 00:00:00", "dedicated_ip": empty_dedicated_ip(), "dedicated_servers": empty_dedicated_servers(), "services": []}
def get_if_within_reminder_period(expiry) -> typing.Union[int, None]:
    exp_dt = State.convert_nordtime_to_datetime(expiry)
    if not exp_dt: return -1
    diff = exp_dt - State.get_current_time()
    if diff.total_seconds() <= 0: return -1
    if diff.days <= 1 and State.config_data.get("plan_reminder_level", 5) == 6: return 6
    elif diff.days <= 3 and State.config_data.get("plan_reminder_level", 5) == 5: return 5
    elif diff.days <= 7 and State.config_data.get("plan_reminder_level", 5) == 4: return 4
    elif diff.days <= 14 and State.config_data.get("plan_reminder_level", 5) == 3: return 3
    elif diff.days <= 30 and State.config_data.get("plan_reminder_level", 5) == 2: return 2
    elif diff.days <= 60 and State.config_data.get("plan_reminder_level", 5) == 1: return 1
    elif diff.days <= 120 and State.config_data.get("plan_reminder_level", 5) == 0: return 0
    else: return -1
def get_if_within_data_usage() -> typing.Union[int, None]:
    usage = State.config_data.get("monthly_data_usage")
    if isinstance(usage, dict):
        cur_date = State.get_current_time()
        total = int(usage.get("download") or 0) + int(usage.get("upload") or 0)
        if usage.get("month") != cur_date.month or usage.get("year") != cur_date.year: total = 0
        if total >= 1_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 8: return 8
        elif total >= 5_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 7: return 7
        elif total >= 10_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 6: return 6
        elif total >= 50_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 5: return 5
        elif total >= 100_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 4: return 4
        elif total >= 250_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 3: return 3
        elif total >= 500_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 2: return 2
        elif total >= 1_024_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 1: return 1
        elif total >= 2_048_000_000_000 and State.config_data.get("usage_reminder_level", 3) == 0: return 0
        else: return -1
    else: return -1
def refresh_data_usage():
    try:
        State.data_reminded = False
        if isinstance(State.config_data.get("monthly_data_usage"), dict) and State.config_data.get("data_usage_reminder") == True:
            res = get_if_within_data_usage()
            selector = {
                8: "1 GB",
                7: "5 GB",
                6: "10 GB",
                5: "50 GB",
                4: "100 GB", 
                3: "250 GB",
                2: "500 GB",
                1: "1 TB",
                0: "2 TB"
            }
            if res != -1: 
                State.successMessageBox(f"Your data usage has exceeded the limit of {selector[res]}!", "NordVPN Data Usage Reminder")
                State.data_reminded = True
            else: State.data_reminded = False
    except Exception as e: State.errorMessage(f"Unable to load data usage information. Exception: {State.trace(e)}")
def is_plan_refresh_due(max_age: int=plan_refresh_interval) -> bool:
    if not State.config_data.get("access_token"): return False
    if last_plan_attempt > 0.0 and (time.monotonic() - last_plan_attempt) < plan_retry_cooldown: return False
    plan_data = State.config_data.get("plan_renewal_data")
    if not isinstance(plan_data, dict) or not plan_data.get("expiry") or not plan_data.get("last_checked"): return True
    try: return (time.time() - float(plan_data.get("last_checked") or 0)) >= max_age
    except Exception: return True
def check_plan_reminder(plan_data: dict=None) -> bool:
    if plan_data is None: plan_data = State.config_data.get("plan_renewal_data")
    if isinstance(plan_data, dict) and plan_data.get("active") and State.config_data.get("plan_renewal_reminder") == True:
        res = get_if_within_reminder_period(plan_data.get("expiry"))
        selector = {
            6: "a day",
            5: "3 days",
            4: "a week",
            3: "2 weeks",
            2: "a month",
            1: "2 months",
            0: "4 months"
        }
        if res != -1:
            State.successMessageBox(f"Your NordVPN plan is expiring in less than {selector[res]}!", "NordVPN Plan Expiry Reminder")
            State.plan_reminded = True
            return True
    State.plan_reminded = False
    return False
def refresh_plan_info(force: bool=True, quiet: bool=False):
    global last_plan_attempt
    try:
        if not State.config_data.get("access_token"):
            prev = State.config_data.get("plan_renewal_data") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
            empty_plan = {"expiry": "0000-00-00 00:00:00", "active": False, "dedicated_ip": empty_dedicated_ip(), "dedicated_servers": empty_dedicated_servers(), "services": []}
            if any(prev.get(k) != empty_plan[k] for k in empty_plan):
                State.config_data["plan_renewal_data"] = empty_plan
                State.save_configuration(quiet=quiet)
                State.update_tray()
            State.plan_reminded = False
            return
        if not force and not is_plan_refresh_due():
            if not State.plan_reminded: check_plan_reminder()
            return
        last_plan_attempt = time.monotonic()
        if not quiet: State.mainMessage("Fetching Plan Renewal Information..")
        plan_renewal_info = get_vpn_renewal_data(quiet=quiet)
        if plan_renewal_info.get("ok"):
            now_ts = int(time.time())
            prev = State.config_data.get("plan_renewal_data") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
            new_plan = {
                "expiry": plan_renewal_info.get("raw_expiry"),
                "active": plan_renewal_info.get("active"),
                "last_checked": now_ts,
                "dedicated_ip": plan_renewal_info.get("dedicated_ip") or empty_dedicated_ip(),
                "dedicated_servers": plan_renewal_info.get("dedicated_servers") or empty_dedicated_servers(),
                "services": plan_renewal_info.get("services") or []
            }
            prev_extras = (prev.get("dedicated_ip") or empty_dedicated_ip(), prev.get("dedicated_servers") or empty_dedicated_servers(), prev.get("services"))
            new_extras = (new_plan["dedicated_ip"], new_plan["dedicated_servers"], new_plan["services"])
            extras_changed = (prev_extras != new_extras) if "services" in prev else False
            changed = (prev.get("expiry") != new_plan["expiry"]) or (prev.get("active") != new_plan["active"]) or extras_changed
            prev_checked = float(prev.get("last_checked") or 0)
            State.config_data["plan_renewal_data"] = new_plan
            if changed:
                State.save_configuration(quiet=quiet)
                State.update_tray()
            elif prev_checked == 0 or (now_ts - prev_checked) >= plan_refresh_interval: State.save_configuration(quiet=True)
            if force or changed or not State.plan_reminded: check_plan_reminder(new_plan)
        else:
            if not State.plan_reminded: check_plan_reminder()
    except Exception as e:
        if not quiet: State.errorMessage(f"Unable to load plan information. Exception: {State.trace(e)}")
def background_plan_tick():
    if not State.config_data.get("access_token"): return
    plan_data = State.config_data.get("plan_renewal_data")
    if not isinstance(plan_data, dict): plan_data = {}
    if is_plan_refresh_due():
        refresh_plan_info(force=False, quiet=True)
        return
    if not State.plan_reminded and State.config_data.get("plan_renewal_reminder") == True and plan_data.get("active") and plan_data.get("expiry"):
        if get_if_within_reminder_period(plan_data.get("expiry")) != -1:
            if last_plan_attempt == 0.0 or (time.monotonic() - last_plan_attempt) >= plan_retry_cooldown: refresh_plan_info(force=True, quiet=True)
            else: check_plan_reminder(plan_data)
def fetch_and_cache_credentials(decrypted_token: str) -> bool:
    creds = State.requests.get("https://api.nordvpn.com/v1/users/services/credentials", auth=["token", decrypted_token], timeout=12, follow_redirects=False)
    if creds.ok and isinstance(creds.json, dict):
        pk = creds.json.get("nordlynx_private_key", "")
        ovpn_u = creds.json.get("username", "")
        ovpn_p = creds.json.get("password", "")
        changed = False
        if ovpn_u: State.config_data["openvpn_username"] = State.encrypt_data("openvpn_username", ovpn_u); changed = True
        if ovpn_p: State.config_data["openvpn_password"] = State.encrypt_data("openvpn_password", ovpn_p); changed = True
        if pk:
            State.private_key = pk
            State.config_data["encrypted_private_key"] = State.encrypt_data("private_key", pk)
            State.config_data["data_encrypted"] = True
            State.save_configuration()
            return True
        if changed:
            State.config_data["data_encrypted"] = True
            State.save_configuration()
    return False
def add_data_usage_to_history(download: int, upload: int):
    if download < 0 or upload < 0: return
    cur_date = State.get_current_time()
    if not isinstance(State.config_data.get("monthly_data_usage"), dict): State.config_data["monthly_data_usage"] = {"month": cur_date.month, "year": cur_date.year, "upload": 0, "download": 0}
    if not isinstance(State.config_data.get("total_data_usage"), dict): State.config_data["total_data_usage"] = {"upload": 0, "download": 0}
    usage = State.config_data["monthly_data_usage"]
    total_usage = State.config_data["total_data_usage"]
    if usage.get("month") != cur_date.month or usage.get("year") != cur_date.year: usage = {"month": cur_date.month, "year": cur_date.year, "upload": 0, "download": 0}
    usage["upload"] = int(usage.get("upload") or 0) + upload
    usage["download"] = int(usage.get("download") or 0) + download
    State.config_data["monthly_data_usage"] = usage
    total_usage["upload"] = int(total_usage.get("upload") or 0) + upload
    total_usage["download"] = int(total_usage.get("download") or 0) + download
    State.config_data["total_data_usage"] = total_usage
    if State.data_reminded == False: refresh_data_usage()
    State.add_data_count += 1
    if State.add_data_count % 60 == 0: State.save_configuration(quiet=True)
def verify_account_ens_state() -> tuple[str, str]:
    global last_plan_attempt
    raw_token = State.config_data.get("access_token", "")
    if not raw_token: return "ok", ""
    try: decrypted_token = State.decode_data("access_token", raw_token)
    except Exception: return "ok", ""
    try:
        creds = State.requests.get("https://api.nordvpn.com/v1/users/services/credentials", auth=["token", decrypted_token], timeout=7, follow_redirects=False)
        if creds.status_code in (401, 403): return "unauthenticated", "Your NordVPN Access Token has expired or been revoked. Please generate a new token in your NordAccount dashboard."
        if creds.ok and isinstance(creds.json, dict):
            new_pk = creds.json.get("nordlynx_private_key", "")
            new_ovpn_user = creds.json.get("username", "") or ""
            new_ovpn_pass = creds.json.get("password", "") or ""
            ovpn_changed = False
            if new_ovpn_user and new_ovpn_pass:
                enc_user = State.config_data.get("openvpn_username") or ""
                enc_pass = State.config_data.get("openvpn_password") or ""
                try: current_user = State.decode_data("openvpn_username", enc_user) if enc_user else ""
                except Exception: current_user = ""
                try: current_pass = State.decode_data("openvpn_password", enc_pass) if enc_pass else ""
                except Exception: current_pass = ""
                if new_ovpn_user != current_user or new_ovpn_pass != current_pass:
                    State.config_data["openvpn_username"] = State.encrypt_data("openvpn_username", new_ovpn_user)
                    State.config_data["openvpn_password"] = State.encrypt_data("openvpn_password", new_ovpn_pass)
                    State.config_data["data_encrypted"] = True
                    ovpn_changed = True
            if new_pk and new_pk != State.private_key:
                State.private_key = new_pk
                State.config_data["encrypted_private_key"] = State.encrypt_data("private_key", new_pk)
                State.save_configuration()
                return "key_rotated", new_pk
            if ovpn_changed:
                State.save_configuration()
                return "ovpn_rotated", new_ovpn_user
        services = State.requests.get("https://api.nordvpn.com/v1/users/services", auth=["token", decrypted_token], timeout=7, follow_redirects=False)
        if services.status_code in (401, 403): return "unauthenticated", "Your NordVPN Access Token has expired or been revoked. Please generate a new token in your NordAccount dashboard."
        if services.ok and isinstance(services.json, list):
            parsed = parse_user_services(services.json, allow_network=False)
            last_plan_attempt = time.monotonic()
            now_ts = int(time.time())
            prev = State.config_data.get("plan_renewal_data") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
            active = parsed["vpn_active"] if parsed["has_vpn"] else bool(prev.get("active"))
            expiry_raw = parsed["vpn_expiry"] if parsed["has_vpn"] else (prev.get("expiry") or "0000-00-00 00:00:00")
            new_plan = {
                "expiry": expiry_raw,
                "active": active,
                "last_checked": now_ts,
                "dedicated_ip": parsed["dedicated_ip"],
                "dedicated_servers": parsed["dedicated_servers"],
                "services": parsed["services"]
            }
            changed = any(prev.get(k) != new_plan[k] for k in ("expiry", "active", "dedicated_ip", "dedicated_servers", "services"))
            prev_checked = float(prev.get("last_checked") or 0)
            State.config_data["plan_renewal_data"] = new_plan
            if changed or prev_checked == 0 or (now_ts - prev_checked) >= plan_refresh_interval: State.save_configuration(quiet=True)
            if parsed["has_vpn"] and not active: return "expired", "Your NordVPN subscription has expired. Please renew your plan to connect."
    except Exception: pass
    return "ok", ""
def evaluate_server_health(server: dict, handshake_age: typing.Optional[float]=None) -> str:
    current_protocol = State.session_data.get("protocol") or "auto"
    if current_protocol == "openvpn":
        transport = str(State.session_data.get("protocol_transport") or "").upper()
        if transport.startswith("TCP"): current_protocol = "openvpn_tcp"
        elif transport.startswith("UDP"): current_protocol = "openvpn_udp"
    if not isinstance(server, dict) or server.get("status") != "online" or not ServerCache.server_supports_protocol(server, current_protocol): return "Maintenance"
    if handshake_age is not None and handshake_age > 180.0: return "Stalled Handshake"
    load = int(server.get("load", 0) or 0)
    if load >= 80: return "Overloaded"
    if load >= 50: return "High Load"
    if load <= 25: return "Excellent"
    return "Good"
