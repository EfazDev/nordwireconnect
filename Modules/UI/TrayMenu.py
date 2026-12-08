"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import typing
import functools
from Modules.Core import State, ServerCache, Account
from Modules.Network import Connection
from Modules.UI import WinTray, ServerPicker, Settings, Plans, Updates

# Runtime
def noop_action(icon, item): return None
def is_connected(icon): return State.session_data["connected"] == True
def ui_action(func: typing.Callable): return lambda icon, item: State.ui_queue.put(func)
def create_mini_func(func: typing.Callable, connected: bool=False):
    def a(icon: State.Icon, item: State.MenuItem): State.addToThread(func, (), connection=False)
    return a
def build_connection_menu():
    return WinTray.Menu(
        WinTray.MenuItem(State.unicon(Settings.differ_to_dns), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_nord_acc), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_channel), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_keepalive), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_mtu), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_server_group), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_configured_protocol), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_allowlist), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_allowlist_domains), noop_action, enabled=False),
        WinTray.Menu.SEPARATOR,
        WinTray.MenuItem("Change DNS Servers", ui_action(Settings.change_dns), visible=lambda icon: State.check_threat_protection_lite() == False),
        WinTray.MenuItem("Change Access Token", ui_action(Settings.change_access_token)),
        WinTray.MenuItem("Change Connection Channel", ui_action(Settings.change_connection_channel)),
        WinTray.MenuItem("Change Persistent Keepalive", ui_action(Settings.change_keepalive)),
        WinTray.MenuItem("Change Tunnel MTU", ui_action(Settings.change_mtu)),
        WinTray.MenuItem("Change Allowlisted Subnets", ui_action(Settings.change_allowlisted_subnets)),
        WinTray.MenuItem("Change Allowlisted Domains", ui_action(Settings.change_allowlisted_domains)),
        WinTray.MenuItem("Server Group", WinTray.Menu(
            *[WinTray.MenuItem(group_label, State.unicon(Settings.change_server_group, [group_key]), checked=State.unicon(State.check_server_group, [group_key]), radio=True, visible=lambda icon, gk=group_key: gk == "all" or State.check_server_group(gk) or ServerCache.group_has_servers(gk)) for group_key, (group_label, _) in State.nord_server_groups.items()]
        )),
        WinTray.MenuItem("Protocol", WinTray.Menu(
            *[WinTray.MenuItem(proto_label, State.unicon(Settings.change_protocol, [proto_key]), checked=State.unicon(State.check_protocol, [proto_key]), radio=True) for proto_key, proto_label in State.vpn_protocols]
        )),
        WinTray.MenuItem(State.unicon(Settings.differ_to_def_loc), ui_action(Settings.save_auto_selected_server_button)),
        WinTray.Menu.SEPARATOR,
        WinTray.MenuItem("Load Swapping", State.unicon(Settings.change_load_swapping), checked=State.unicon(State.check_load_swapping), radio=True),
        WinTray.MenuItem(State.unicon(Settings.differ_to_load_swap_usage), ui_action(Settings.change_load_swap_threshold), visible=State.unicon(State.check_load_swapping)),
        WinTray.MenuItem("Auto Reconnect", State.unicon(Settings.change_auto_connect), checked=State.unicon(State.check_auto_connect), radio=True),
        WinTray.MenuItem("Split Private LAN Routing", State.unicon(Settings.change_split_lan_routing), checked=State.unicon(State.check_split_lan_routing), radio=True),
        WinTray.MenuItem("Routing Leak Protection", State.unicon(Settings.change_routing_leak_protection), checked=State.unicon(State.check_routing_leak_protection), radio=True),
        WinTray.MenuItem("Cache NordVPN DNS IPs", State.unicon(Settings.change_dns_ip_cache_fallback), checked=State.unicon(State.check_dns_ip_cache_fallback), radio=True),
        WinTray.MenuItem("Instant-Reject IPv6", State.unicon(Settings.change_instant_reject_ipv6), checked=State.unicon(State.check_instant_reject_ipv6), radio=True),
        WinTray.MenuItem("Post-Quantum Encryption", State.unicon(Settings.change_post_quantum), checked=State.unicon(State.check_post_quantum), radio=True),
        WinTray.MenuItem("Loss Connect Protection", State.unicon(Settings.change_loss_connect_protection), checked=State.unicon(State.check_loss_connect_protection), radio=True),
        WinTray.MenuItem("Server Health Monitor", State.unicon(Settings.change_server_health_monitor), checked=State.unicon(State.check_server_health_monitor), radio=True),
        WinTray.MenuItem("Threat Protection Lite", State.unicon(Settings.change_threat_protection_lite), checked=State.unicon(State.check_threat_protection_lite), radio=True),
    )
def build_plan_menu():
    return WinTray.Menu(
        WinTray.MenuItem(State.unicon(Plans.differ_to_renewal_active), noop_action, enabled=False, radio=True),
        WinTray.MenuItem(State.unicon(Plans.differ_to_renewal_date), noop_action, enabled=False, radio=True),
        WinTray.MenuItem(State.unicon(Plans.differ_to_renewal_remaining), noop_action, enabled=False, radio=True),
        WinTray.Menu.SEPARATOR,
        WinTray.MenuItem(State.unicon(Plans.differ_to_dedicated_ip_status), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Plans.differ_to_dedicated_ip_expiry), noop_action, enabled=False, visible=lambda icon: Plans.has_dedicated_ip_plan()),
        WinTray.MenuItem(State.unicon(Plans.differ_to_dedicated_servers_status), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Plans.differ_to_additional_plans_summary), noop_action, enabled=False),
        WinTray.MenuItem("View Dedicated IP", ui_action(Plans.view_dedicated_ip_details)),
        WinTray.MenuItem("View All Plans", ui_action(Plans.view_all_plans_details)),
        WinTray.Menu.SEPARATOR,
        WinTray.MenuItem("Plan Renewal Reminder", State.unicon(Settings.change_plan_renewal_reminder), checked=State.unicon(State.check_plan_renewal_reminder), radio=True),
        WinTray.MenuItem("Reminder Level", WinTray.Menu(*[
            WinTray.MenuItem(f"Level {level} ({label})", State.unicon(Settings.change_reminder_level, [level]), checked=State.unicon(State.check_reminder_level, [level]), radio=True)
            for level, label in ((6, "1 day"), (5, "3 days"), (4, "1 week"), (3, "2 weeks"), (2, "1 month"), (1, "2 months"), (0, "4 months"))
        ])),
        WinTray.MenuItem("Refresh Plan Information", create_mini_func(Account.refresh_plan_info)),
        WinTray.MenuItem("Open NordVPN Dashboard", State.unicon(Settings.open_nord_dashboard)),
    )
def build_data_usage_menu():
    return WinTray.Menu(
        WinTray.MenuItem(State.unicon(Settings.differ_to_monthly_data_usage), noop_action, enabled=False, radio=True),
        WinTray.MenuItem(State.unicon(Settings.differ_to_total_data_usage), noop_action, enabled=False, radio=True),
        WinTray.MenuItem("Data Usage Reminder (Monthly)", State.unicon(Settings.change_data_usage_reminder), checked=State.unicon(State.check_data_usage_reminder), radio=True),
        WinTray.MenuItem("Usage Level", WinTray.Menu(*[
            WinTray.MenuItem(f"Level {level} ({label})", State.unicon(Settings.change_usage_level, [level]), checked=State.unicon(State.check_usage_level, [level]), radio=True)
            for level, label in ((8, "1 GB"), (7, "5 GB"), (6, "10 GB"), (5, "50 GB"), (4, "100 GB"), (3, "250 GB"), (2, "500 GB"), (1, "1 TB"), (0, "2 TB"))
        ])),
    )
def build_app_menu():
    return WinTray.Menu(
        WinTray.MenuItem("Notifications", State.unicon(Settings.change_notifications), checked=State.unicon(State.check_notifications), radio=True),
        WinTray.MenuItem("Optimize Server List", State.unicon(Settings.change_server_list), checked=State.unicon(State.check_server_list), radio=True),
        WinTray.MenuItem("Add ASNs to Server List", State.unicon(Settings.change_asn_server_list), checked=State.unicon(State.check_asn_server_list), radio=True),
        WinTray.MenuItem("Auto Check for Updates", State.unicon(Settings.change_autoupdates), checked=State.unicon(State.check_autoupdates), radio=True),
        WinTray.MenuItem("Beta Updates", State.unicon(Settings.change_beta_updates), checked=State.unicon(State.check_beta_updates), radio=True),
        WinTray.MenuItem("Debug Mode", State.unicon(Settings.change_debug_mode), checked=State.unicon(State.check_debug_mode), radio=True),
        WinTray.MenuItem("Track Servers Connected", State.unicon(Settings.change_track_servers), checked=State.unicon(State.check_track_servers), radio=True),
    )
def build_tools_menu():
    return WinTray.Menu(
        WinTray.MenuItem("Set Shortcuts", create_mini_func(State.unicon(Updates.setup_shortcuts, [True]))),
        WinTray.MenuItem("Clear Server Connected History", create_mini_func(State.unicon(ServerPicker.clear_server_connected_history))),
        WinTray.MenuItem("Brute End Wireguard", create_mini_func(Connection.brute_end_wireguard)),
        WinTray.MenuItem("Reset DNS Cache", create_mini_func(Settings.reset_dns_cache)),
        WinTray.MenuItem("Clear Cached NordVPN DNS IPs", create_mini_func(Settings.clear_cached_nord_dns_ips)),
        WinTray.MenuItem("Reset Server Cache", lambda icon, item: State.addToThread(ServerCache.run_cache, (True,))),
        WinTray.MenuItem("Reset Networking", ui_action(Settings.reset_networking)),
        WinTray.MenuItem("Clear Wireguard .conf Files", ui_action(Settings.clear_wireguard_conf_files)),
        WinTray.MenuItem("Clear Configuration", ui_action(Settings.clear_configuration)),
        WinTray.MenuItem("Clear Configuration (except Account)", ui_action(Settings.clear_configuration_except_account)),
    )
def build_tray_menu():
    return WinTray.Menu(
        WinTray.MenuItem("NordWireConnect", noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_status), noop_action, enabled=False),
        WinTray.MenuItem(State.unicon(Settings.differ_to_city), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_ip_add), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_hostname), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_load), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_health), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_encryption), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_active_protocol), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_session_time), noop_action, enabled=False, visible=is_connected),
        WinTray.MenuItem(State.unicon(Settings.differ_to_data_usage), noop_action, enabled=False, visible=is_connected),
        WinTray.Menu.SEPARATOR,
        WinTray.MenuItem(State.unicon(Connection.differ_from_status_text), create_mini_func(Connection.differ_from_status_action, connected=True)),
        WinTray.MenuItem("Reconnect Servers", create_mini_func(Connection.differ_from_status_action2, connected=True), visible=is_connected),
        WinTray.MenuItem("Pause VPN", WinTray.Menu(*[
            WinTray.MenuItem(label, create_mini_func(functools.partial(Connection.pause_vpn, seconds, label))) for seconds, label in State.pause_intervals
        ]), visible=is_connected),
        WinTray.MenuItem("Cancel Pause", create_mini_func(Connection.cancel_pause_vpn), visible=lambda icon: Connection.is_vpn_paused()),
        WinTray.MenuItem("Servers", ui_action(ServerPicker.connect_selected_server_button)),
        WinTray.MenuItem("History", ui_action(ServerPicker.connect_history_server_button)),
        WinTray.MenuItem("Configuration", WinTray.Menu(
            WinTray.MenuItem("Connection", build_connection_menu()),
            WinTray.MenuItem("Plan", build_plan_menu()),
            WinTray.MenuItem("Data Usage", build_data_usage_menu()),
            WinTray.MenuItem("App", build_app_menu()),
            WinTray.MenuItem("Tools", build_tools_menu()),
        )),
        WinTray.MenuItem("About NordWireConnect", State.unicon(Updates.about)),
        WinTray.MenuItem("Check for Updates", create_mini_func(Updates.check_for_updates)),
        WinTray.MenuItem("Check for Protocol Updates", create_mini_func(Updates.check_for_protocol_updates)),
        WinTray.MenuItem("Quit", State.unicon(Updates.quit_app)),
    )
