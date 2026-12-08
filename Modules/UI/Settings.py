"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import copy
import ipaddress
import webbrowser
from Modules.UI import Widgets, ServerPicker
from Modules.Network import Networking, Connection
from Modules.Core import State, ServerCache, Account
messagebox = State.messagebox
simpledialog = Widgets.simpledialog

# Runtime
def save_auto_selected_server_button():
    selected_server = ServerPicker.select_server_list("Please select a server to save as a default location!")
    if not selected_server: return
    default_location(selected_server["tunnel_id"], selected_server["exact_mode"])
    State.update_tray()
def reset_dns_cache():
    try:
        State.mainMessage("Resetting DNS Cache..")
        State.system_class.reset_dns_cache()
        State.successMessageBox("Successfully reset DNS Cache!", "NordWireConnect")
    except Exception as e: State.errorMessage(f"Unable to reset DNS Cache: {State.trace(e)}")
def reset_networking():
    try:
        if messagebox.askyesno("Reset Networking", "Are you sure you want to reset Networking?\nThis will require administrator permissions and rebooting.", icon="question"):
            State.mainMessage("Resetting Networking..")
            State.system_class.reset_networking()
    except Exception as e: State.errorMessage(f"Unable to reset Networking: {State.trace(e)}")
def clear_wireguard_conf_files():
    try:
        if messagebox.askyesno("Clear Wireguard .conf Files", "Are you sure you want to clear all Wireguard .conf files?", icon="question"):
            State.mainMessage("Clearing Wireguard .conf files..")
            State.system_class.clear_wireguard_conf_files()
            State.send_command("clear-tunnel-conf", timeout=8)
    except Exception as e: State.errorMessage(f"Unable to clear Wireguard .conf files: {State.trace(e)}")
def clear_configuration():
    try:
        if messagebox.askyesno("Clear Configuration", "Are you sure you want to clear all NordWireConnect configuration data?", icon="question"):
            def run_clear():
                try:
                    Connection.disconnect()
                    State.mainMessage("Clearing configuration data..")
                    State.config_data.clear()
                    State.config_data.update(copy.deepcopy(State.base_config))
                    State.private_key = None
                    State.plan_reminded = False
                    State.data_reminded = False
                    State.save_configuration()
                    State.update_tray()
                except Exception as e: State.errorMessage(f"Unable to clear configuration data: {State.trace(e)}")
            State.addToThread(run_clear, ())
    except Exception as e: State.errorMessage(f"Unable to clear configuration data: {State.trace(e)}")
def clear_configuration_except_account():
    try:
        if messagebox.askyesno("Clear Configuration (except Account)", "Are you sure you want to clear all NordWireConnect configuration data except your NordVPN Account Authentication Data?", icon="question"):
            def run_clear_keep_account():
                try:
                    Connection.disconnect()
                    State.mainMessage("Clearing configuration data (without account)..")
                    config_path = os.path.join(State.app_data_path, "ConnectConfig.json")
                    keep_keys = {"access_token", "encrypted_private_key", "username", "openvpn_username", "openvpn_password", "nordvpn_email", "data_encrypted"}
                    for k in list(State.config_data.keys()):
                        if k not in keep_keys: State.config_data[k] = copy.deepcopy(State.base_config.get(k))
                    State.write_json_atomic(config_path, State.config_data, indent=4)
                    State.load_configuration()
                    State.update_tray()
                except Exception as e: State.errorMessage(f"Unable to clear configuration data: {State.trace(e)}")
            State.addToThread(run_clear_keep_account, ())
    except Exception as e: State.errorMessage(f"Unable to clear configuration data: {State.trace(e)}")
def change_dns():
    inputted = simpledialog.askstring(title="DNS Input", prompt="Enter IPv4 DNS servers to use (comma separated):", initialvalue=State.config_data.get("dns", "103.86.96.100, 103.86.99.100"))
    if inputted is None: return
    added = []
    for token in inputted.split(","):
        part = token.strip()
        if not part: continue
        try:
            ip_obj = ipaddress.IPv4Address(part)
            if ip_obj.is_loopback or ip_obj.is_multicast or ip_obj.is_unspecified: continue
            ip_str = str(ip_obj)
            if ip_str not in added: added.append(ip_str)
        except Exception: pass
    if added:
        State.config_data["dns"] = ", ".join(added)
        State.save_configuration()
        State.successMessageBox(f"Successfully changed DNS to: {', '.join(added)}", "NordWireConnect")
        if State.session_data.get("connected") == True: Connection.differ_from_status_action2()
        State.update_tray()
    else: State.errorMessage("No valid DNS servers were provided.")
def change_access_token():
    inputted = simpledialog.askstring(title="Access Token Input", prompt="Enter your generated NordVPN Access Token from the NordVPN website (https://my.nordaccount.com/dashboard/nordvpn/):", show="*")
    if inputted is None: return
    inputted = inputted.strip()
    if len(inputted) > 50:
        def run_auth():
            try:
                test_request = State.requests.get("https://api.nordvpn.com/v1/users/services/credentials", auth=["token", inputted], timeout=12, follow_redirects=False)
                if test_request.ok and isinstance(test_request.json, dict):
                    test_request2 = State.requests.get("https://api.nordvpn.com/v1/users/current", auth=["token", inputted], timeout=12, follow_redirects=False)
                    if test_request2.ok and isinstance(test_request2.json, dict):
                        req_creds, req_user = test_request.json, test_request2.json
                        State.config_data["openvpn_username"] = State.encrypt_data("openvpn_username", req_creds.get("username", ""))
                        State.config_data["openvpn_password"] = State.encrypt_data("openvpn_password", req_creds.get("password", ""))
                        State.config_data["nordvpn_email"] = req_user.get("email", "")
                        State.config_data["username"] = req_user.get("username", "")
                        State.config_data["access_token"] = State.encrypt_data("access_token", inputted)
                        State.private_key = req_creds.get("nordlynx_private_key", "")
                        if State.private_key: State.config_data["encrypted_private_key"] = State.encrypt_data("private_key", State.private_key)
                        State.config_data["data_encrypted"] = True
                        State.successMessageBox(f"Successfully logged into {req_user.get('email')}!", "NordWireConnect")
                        State.plan_reminded = False
                        State.save_configuration()
                        Account.refresh_plan_info(True, True)
                        State.update_tray()
                    else: State.errorMessage("The provided NordVPN Access Token is invalid.")
                else: State.errorMessage("The provided NordVPN Access Token is invalid.")
            except Exception as e: State.errorMessage(f"Unable to verify Access Token: {State.trace(e)}")
        State.addToThread(run_auth, ())
    else: State.errorMessage("The provided NordVPN Access Token is invalid.")
def change_connection_channel():
    current_channel = State.config_data.get("connection_channel")
    inputted = simpledialog.askstring(title="Connection Channel Input", prompt="Enter the Connection Channel you would like to assign this computer (1-10) (enter \"none\" for no channels):", initialvalue="none" if current_channel is None else str(current_channel))
    if inputted is None: return
    try:
        if inputted.strip().lower() == "none":
            State.config_data["connection_channel"] = None
            State.successMessageBox("Successfully cleared Connection Channel!", "NordWireConnect")
            State.save_configuration()
            State.update_tray()
            return
        val = int(inputted.strip())
        if 1 <= val <= 10:
            State.config_data["connection_channel"] = val
            State.successMessageBox(f"Successfully changed Connection Channel to {val}!", "NordWireConnect")
            State.save_configuration()
            State.update_tray()
        else: State.errorMessage("The given channel number is not in range from 1 to 10.")
    except Exception: State.errorMessage("The given channel number is invalid.")
def change_keepalive():
    inputted = simpledialog.askinteger(title="Persistent Keepalive Input", prompt="Enter the amount of keepalive (seconds) you would like to set (1-999):", initialvalue=State.config_data.get("persistent_keepalive", 25), minvalue=1, maxvalue=999)
    if inputted is None: return
    try:
        if 1 <= inputted <= 999:
            State.config_data["persistent_keepalive"] = inputted
            State.successMessageBox(f"Successfully changed Persistent Keepalive to {inputted}s!", "NordWireConnect")
            State.save_configuration()
            if State.session_data.get("connected") == True: Connection.differ_from_status_action2()
            State.update_tray()
        else: State.errorMessage("The given keepalive value is not in range from 1 to 999.")
    except Exception: State.errorMessage("The given keepalive value is invalid.")
def change_mtu():
    current_mtu = State.config_data.get("mtu", None)
    inputted = simpledialog.askstring(title="WireGuard MTU Input", prompt="Enter WireGuard interface MTU (1280-1500, or \"auto\" for dynamic NordLynx MTU):", initialvalue="auto" if not current_mtu else str(current_mtu))
    if inputted is None: return
    text_val = inputted.strip().lower()
    if text_val == "auto":
        State.config_data["mtu"] = None
        State.save_configuration()
        State.successMessageBox(f"Successfully set WireGuard MTU to Auto ({Networking.resolve_nordlynx_mtu()})!", "NordWireConnect")
        if State.session_data["connected"] == True: Connection.differ_from_status_action2()
        State.update_tray()
        return
    try:
        mtu_val = int(text_val)
        if 1280 <= mtu_val <= 1500:
            State.config_data["mtu"] = mtu_val
            State.save_configuration()
            State.successMessageBox(f"Successfully changed WireGuard MTU to {mtu_val}!", "NordWireConnect")
            if State.session_data["connected"] == True: Connection.differ_from_status_action2()
            State.update_tray()
        else: State.errorMessage("MTU must be between 1280 and 1500 (or \"auto\").")
    except Exception: State.errorMessage("Invalid MTU value. Enter 1280-1500 or \"auto\".")
def change_allowlisted_subnets():
    current_val = ", ".join(State.config_data.get("allowlisted_subnets") or [])
    inputted = simpledialog.askstring(title="Allowlisted Subnets Input", prompt="Enter comma-separated CIDRs/IPs to bypass VPN (e.g. 192.168.50.0/24, 1.2.3.4):", initialvalue=current_val)
    if inputted is None: return
    valid, invalid = [], []
    for raw_item in inputted.split(","):
        token = raw_item.strip()
        if not token: continue
        try:
            net = ipaddress.ip_network(token, strict=False)
            if net.prefixlen < 8: invalid.append(f"{token} (prefix < /8)")
            elif str(net) not in valid: valid.append(str(net))
        except Exception: invalid.append(token)
    if invalid:
        State.errorMessage(f"Ignored invalid or overly wide subnet(s): {', '.join(invalid)}")
        if not valid and inputted.strip(): return
    State.config_data["allowlisted_subnets"] = valid
    State.save_configuration()
    State.successMessageBox(f"Allowlisted subnets set to: {', '.join(valid) if valid else 'None'}", "NordWireConnect")
    if State.session_data.get("connected") == True: Connection.differ_from_status_action2()
    State.update_tray()
def change_allowlisted_domains():
    current_val = ", ".join(State.config_data.get("allowlisted_domains") or [])
    inputted = simpledialog.askstring(title="Allowlisted Domains Input", prompt="Enter comma-separated domains to bypass VPN (e.g. mybank.com, local.service.net):", initialvalue=current_val)
    if inputted is None: return
    valid, invalid = [], []
    for raw_item in inputted.split(","):
        token = raw_item.strip()
        if not token: continue
        domain = Networking.normalize_allowlist_domain(token)
        if not domain: invalid.append(token)
        elif domain not in valid: valid.append(domain)
    if invalid:
        State.errorMessage(f"Ignored invalid domain(s): {', '.join(invalid)}")
        if not valid and inputted.strip(): return
    State.config_data["allowlisted_domains"] = valid
    State.save_configuration()
    def run_domains():
        resolved = Networking.resolve_allowlisted_domains(valid, force=True) if valid else ()
        if valid: State.successMessageBox(f"Allowlisted domains set to: {', '.join(valid)} ({len(resolved)} resolved IP(s))", "NordWireConnect")
        else: State.successMessageBox("Allowlisted domains set to: None", "NordWireConnect")
        if State.session_data.get("connected") == True: Connection.differ_from_status_action2()
        State.update_tray()
    State.addToThread(run_domains, ())
def change_load_swap_threshold():
    inputted = simpledialog.askinteger(title="Load Swapping Threshold Input", prompt="Enter the load percentage threshold for swapping servers (0-100):", initialvalue=State.config_data.get("load_swapping_threshold", 50), minvalue=0, maxvalue=100)
    if inputted is None: return
    try:
        if 0 <= inputted <= 100:
            State.config_data["load_swapping_threshold"] = inputted
            State.successMessageBox(f"Successfully changed Load Swapping Threshold to {inputted}%!", "NordWireConnect")
            State.save_configuration()
            State.update_tray()
        else: State.errorMessage("The given load percentage is not in range from 0 to 100.")
    except Exception: State.errorMessage("The given load percentage is invalid.")
def open_nord_dashboard():
    try: webbrowser.open("https://my.nordaccount.com/dashboard/nordvpn/")
    except Exception as e: State.errorMessage(f"Unable to open NordVPN Dashboard: {State.trace(e)}")
def default_location(server_name: str, exact_mode: str=None):
    if exact_mode: State.config_data["default_location"] = f"{exact_mode}_{server_name}"
    else: State.config_data["default_location"] = server_name
    State.save_configuration()
def toggle_bool_setting(key: str, default: bool, reconnect: bool=False):
    State.config_data[key] = not State.config_data.get(key, default)
    State.save_configuration()
    if reconnect and State.session_data.get("connected") == True: Connection.differ_from_status_action2()
    State.update_tray()
def change_load_swapping(): toggle_bool_setting("load_swapping", False)
def change_auto_connect(): toggle_bool_setting("auto_connect", True)
def change_notifications(): toggle_bool_setting("notifications", True)
def change_server_list():
    State.config_data["optimize_server_list"] = not State.config_data.get("optimize_server_list", False)
    State.save_configuration()
    State.addToThread(ServerCache.run_cache, (True,))
    State.update_tray()
def change_asn_server_list():
    State.config_data["asn_server_list"] = not State.config_data.get("asn_server_list", False)
    State.save_configuration()
    if State.config_data["asn_server_list"]: State.addToThread(ServerCache.premap_server_asns, (None, False, True))
    State.update_tray()
def change_autoupdates(): toggle_bool_setting("check_for_updates", True)
def change_split_lan_routing(): toggle_bool_setting("split_lan_routing", False, reconnect=True)
def change_loss_connect_protection(): toggle_bool_setting("loss_connect_protection", True)
def change_plan_renewal_reminder():
    State.config_data["plan_renewal_reminder"] = not State.config_data.get("plan_renewal_reminder", True)
    State.plan_reminded = False
    State.save_configuration()
    State.update_tray()
def change_data_usage_reminder(): toggle_bool_setting("data_usage_reminder", False)
def change_beta_updates(): toggle_bool_setting("beta_updates", False)
def change_debug_mode():
    enabled = not State.debug_mode
    State.config_data["debug_mode"] = enabled
    State.debug_mode = enabled
    State.save_configuration()
    if enabled:
        State.system_class.enable_debug_console(f"NordWireConnect v{State.version} - Debugging", on_streams_changed=State._rebind_terminal_streams)
        State.warnMessage("Debug Mode enabled (disable from tray menu to close console).")
    else:
        State.warnMessage("Debug Mode disabled.")
        State.system_class.disable_debug_console(on_streams_changed=State._rebind_terminal_streams)
    State.update_tray()
def change_track_servers(): toggle_bool_setting("track_servers", False)
def change_reminder_level(level_index):
    State.config_data["plan_reminder_level"] = level_index
    State.plan_reminded = False
    State.save_configuration()
    State.update_tray()
def change_usage_level(level_index):
    State.config_data["usage_reminder_level"] = level_index
    State.save_configuration()
    State.update_tray()
def change_threat_protection_lite(): toggle_bool_setting("threat_protection_lite", False, reconnect=True)
def change_routing_leak_protection(): toggle_bool_setting("routing_leak_protection", True, reconnect=True)
def change_dns_ip_cache_fallback():
    State.config_data["dns_ip_cache_fallback"] = not State.config_data.get("dns_ip_cache_fallback", True)
    State.save_configuration()
    if State.config_data["dns_ip_cache_fallback"]: State.addToThread(Networking.warm_nord_dns_cache, ())
    State.update_tray()
def clear_cached_nord_dns_ips():
    try:
        Networking.clear_dns_ip_cache()
        State.successMessageBox("Successfully cleared cached NordVPN DNS IPs!", "NordWireConnect")
    except Exception as e: State.errorMessage(f"Unable to clear cached NordVPN DNS IPs: {State.trace(e)}")
def change_instant_reject_ipv6():
    State.config_data["instant_reject_ipv6"] = not State.config_data.get("instant_reject_ipv6", True)
    State.save_configuration()
    if State.session_data.get("connected") == True: State.addToThread(State.send_command, ("set-ipv6-instant-reject", {"enabled": State.check_instant_reject_ipv6(), "split_lan": State.check_split_lan_routing(), "reject_ipv6_cidrs": Networking.compute_instant_reject_ipv6_cidrs()}, 10))
    State.update_tray()
def change_post_quantum(): toggle_bool_setting("post_quantum", True, reconnect=True)
def change_server_health_monitor(): toggle_bool_setting("server_health_monitor", True)
def change_server_group(group_key: str):
    if group_key not in State.nord_server_groups: return
    prev_group = State.config_data.get("server_group") or "all"
    if group_key == prev_group: return
    State.config_data["server_group"] = group_key
    State.save_configuration()
    if State.session_data.get("connected") == True: Connection.differ_from_status_action2(prev_server_group=prev_group)
    State.update_tray()
def change_protocol(proto_key: str):
    if proto_key not in State.valid_vpn_protocols: return
    prev_proto = (State.config_data.get("protocol") or "auto").lower()
    if proto_key == prev_proto: return
    State.config_data["protocol"] = proto_key
    State.save_configuration()
    if State.session_data.get("connected") == True: Connection.differ_from_status_action2(prev_protocol=prev_proto)
    State.update_tray()
def differ_to_status(): return State.session_data.get("connection_text") or "Not Connected"
def differ_to_city() -> str:
    server = State.session_data.get("server")
    if State.session_data.get("connected") == True and isinstance(server, dict): return f"City: {ServerCache.get_server_location(server)[1] or 'N/A'}"
    return "City: N/A"
def differ_to_ip_add() -> str:
    server = State.session_data.get("server")
    if State.session_data.get("connected") == True and isinstance(server, dict): return f"IP Address: {server.get('station', 'N/A')}"
    return "IP Address: N/A"
def differ_to_hostname() -> str:
    server = State.session_data.get("server")
    if State.session_data.get("connected") == True and isinstance(server, dict): return f"Hostname: {server.get('hostname', 'N/A')}"
    return "Hostname: N/A"
def differ_to_load() -> str:
    if State.session_data.get("connected") == True and State.session_data.get("current_load") is not None: return f"Load: {State.session_data.get('current_load')}%"
    return "Load: N/A"
def differ_to_health() -> str:
    if State.session_data.get("connected") == True: return f"Health: {State.session_data.get('server_health') or 'Good'}"
    return "Health: N/A"
def differ_to_encryption() -> str:
    if State.session_data.get("connected") == True:
        if State.session_data.get("protocol") == "openvpn": return "Encryption: OpenVPN (AES-256-GCM / TLS)"
        if State.session_data.get("post_quantum"): return f"Encryption: Post-Quantum (Kyber768 v{State.session_data.get('pq_version') or 1})"
        return "Encryption: Standard (X25519)"
    return "Encryption: N/A"
def differ_to_active_protocol() -> str:
    if State.session_data.get("connected") == True:
        proto = State.session_data.get("protocol") or "wireguard"
        transport = State.session_data.get("protocol_transport")
        if proto == "openvpn": return f"Protocol: OpenVPN ({transport or 'TCP'})"
        return f"Protocol: WireGuard ({transport or 'NordLynx'})"
    return "Protocol: N/A"
def differ_to_session_time() -> str:
    if State.session_data.get("connected") == True: return f"Session Time: {State.format_seconds(State.session_data.get('session_time') or 0)}"
    return "Session Time: N/A"
def differ_to_data_usage() -> str:
    if State.session_data.get("connected") == True: return f"Data Usage: {State.session_data.get('download_data_usage') or 'N/A'} ⬇️, {State.session_data.get('upload_data_usage') or 'N/A'} ⬆️"
    return "Data Usage: N/A"
def differ_to_monthly_data_usage() -> str:
    usage = State.config_data.get("monthly_data_usage")
    if isinstance(usage, dict):
        cur_date = State.get_current_time()
        if usage.get("month") != cur_date.month or usage.get("year") != cur_date.year: return "Monthly Data Usage: N/A"
        return f"Monthly Data Usage: {State.format_wireguard_bytes(int(usage.get('download') or 0))} ⬇️, {State.format_wireguard_bytes(int(usage.get('upload') or 0))} ⬆️"
    return "Monthly Data Usage: N/A"
def differ_to_total_data_usage() -> str:
    usage = State.config_data.get("total_data_usage")
    if isinstance(usage, dict): return f"Total Data Usage: {State.format_wireguard_bytes(int(usage.get('download') or 0))} ⬇️, {State.format_wireguard_bytes(int(usage.get('upload') or 0))} ⬆️"
    return "Total Data Usage: N/A"
def differ_to_dns() -> str:
    if State.check_threat_protection_lite(): return "DNS Servers: Threat Protection Lite"
    return f"DNS Servers: {State.config_data.get('dns') or '103.86.96.100, 103.86.99.100'}"
def differ_to_nord_acc() -> str: return f"Account: {State.config_data.get('username') or 'N/A'} (Token {len(State.config_data.get('access_token') or '') > 60 and 'Given' or 'Ungiven'})"
def differ_to_channel() -> str:
    channel = State.config_data.get("connection_channel")
    return f"Connection Channel: {channel if channel is not None else 'N/A'}"
def differ_to_keepalive() -> str: return f"Persistent Keepalive: {State.config_data.get('persistent_keepalive', 25)}s"
def differ_to_mtu() -> str:
    if isinstance(State.config_data.get("mtu"), int): return f"WireGuard MTU: {State.config_data['mtu']}"
    return f"WireGuard MTU: Auto ({State.active_tunnel_mtu or 1420})"
def differ_to_allowlist() -> str:
    subnets = State.config_data.get("allowlisted_subnets") or []
    return f"Allowlisted Subnets: {len(subnets)} rule(s)" if subnets else "Allowlisted Subnets: None"
def differ_to_allowlist_domains() -> str:
    domains = State.config_data.get("allowlisted_domains") or []
    return f"Allowlisted Domains: {len(domains)} domain(s)" if domains else "Allowlisted Domains: None"
def differ_to_server_group() -> str: return f"Server Group: {State.nord_server_groups.get(State.config_data.get('server_group') or 'all', ('All Servers', None))[0]}"
def differ_to_configured_protocol() -> str:
    proto = (State.config_data.get("protocol") or "auto").lower()
    label = dict((k, v) for k, v in State.vpn_protocols).get(proto, "Auto (WireGuard -> OpenVPN)")
    return f"Protocol: {label}"
def differ_to_def_loc() -> str:
    default_loc = State.config_data.get("default_location")
    if isinstance(default_loc, str) and default_loc and default_loc.lower() != "auto" and "_" in default_loc:
        _, server_loc = default_loc.split("_", 1)
        return f"Default Location: {server_loc}"
    return "Default Location: Auto"
def differ_to_load_swap_usage() -> str: return f"Load Swapping Threshold: {State.config_data.get('load_swapping_threshold', 50)}%"
