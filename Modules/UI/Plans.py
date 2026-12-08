"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import typing
import tkinter as tk
from Modules.Network import Connection
from Modules.Core import State, Account
from Modules.UI import Widgets, Settings

# Runtime
def format_plan_expiry(raw_expiry: typing.Optional[str]) -> str:
    if not raw_expiry or raw_expiry == "0000-00-00 00:00:00": return "N/A"
    expiry_date = State.convert_nordtime_to_datetime(raw_expiry)
    if not expiry_date: return "N/A"
    return expiry_date.astimezone().strftime("%a %B %d, %Y at %H:%M:%S")
def format_plan_remaining(raw_expiry: typing.Optional[str]) -> str:
    if not raw_expiry or raw_expiry == "0000-00-00 00:00:00": return "N/A"
    expiry_date = State.convert_nordtime_to_datetime(raw_expiry)
    if not expiry_date: return "N/A"
    time_diff = expiry_date - State.get_current_time()
    if time_diff.total_seconds() <= 0: return "Expired"
    parts = []
    if time_diff.days > 0: parts.append(f"{time_diff.days} days")
    hours = time_diff.seconds // 3600
    if hours > 0: parts.append(f"{hours} hours")
    minutes = (time_diff.seconds % 3600) // 60
    if minutes > 0: parts.append(f"{minutes} minutes")
    seconds = time_diff.seconds % 60
    if seconds > 0: parts.append(f"{seconds} seconds")
    if not parts: return "< 1 second"
    return ", ".join(parts)
def differ_to_renewal_active() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    if isinstance(plan_data, dict) and plan_data.get("active"): return "Plan Active: True"
    return "Plan Active: False"
def differ_to_renewal_date() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    if isinstance(plan_data, dict) and plan_data.get("active") and plan_data.get("expiry"): return f"Plan Renewal Date: {format_plan_expiry(plan_data['expiry'])}"
    return "Plan Renewal Date: N/A"
def differ_to_renewal_remaining() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    if isinstance(plan_data, dict) and plan_data.get("active") and plan_data.get("expiry"): return f"Plan Renewal Remaining: {format_plan_remaining(plan_data['expiry'])}"
    return "Plan Renewal Remaining: N/A"
def has_dedicated_ip_plan() -> bool:
    plan_data = State.config_data.get("plan_renewal_data")
    dedicated_ip = plan_data.get("dedicated_ip") if isinstance(plan_data, dict) else None
    return bool(isinstance(dedicated_ip, dict) and (dedicated_ip.get("active") or (dedicated_ip.get("expiry") and dedicated_ip.get("expiry") != "0000-00-00 00:00:00")))
def differ_to_dedicated_ip_status() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    dedicated_ip = plan_data.get("dedicated_ip") if isinstance(plan_data, dict) else None
    if isinstance(dedicated_ip, dict) and dedicated_ip.get("active"):
        ids = dedicated_ip.get("server_ids") or []
        return f"Dedicated IP: Active ({len(ids)} IP(s))" if ids else "Dedicated IP: Active"
    return "Dedicated IP: Inactive"
def differ_to_dedicated_ip_expiry() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    dedicated_ip = plan_data.get("dedicated_ip") if isinstance(plan_data, dict) else None
    if isinstance(dedicated_ip, dict) and dedicated_ip.get("expiry") and dedicated_ip.get("expiry") != "0000-00-00 00:00:00": return f"Dedicated IP Expiry: {format_plan_expiry(dedicated_ip['expiry'])}"
    return "Dedicated IP Expiry: N/A"
def differ_to_dedicated_servers_status() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    dedicated_servers = plan_data.get("dedicated_servers") if isinstance(plan_data, dict) else None
    if isinstance(dedicated_servers, dict) and dedicated_servers.get("active"): return "Dedicated Servers: Active"
    return "Dedicated Servers: Inactive"
def differ_to_additional_plans_summary() -> str:
    plan_data = State.config_data.get("plan_renewal_data")
    services = (plan_data.get("services") or []) if isinstance(plan_data, dict) else []
    extras = [s for s in services if isinstance(s, dict) and s.get("identifier") not in ("vpn", "dedicated_ip", "dedicated_servers")]
    if not extras: return "Additional Plans: None"
    extras.sort(key=lambda x: (not bool(x.get("active")), str(x.get("name") or "").lower()))
    names = [f"{x.get('name') or 'Unknown'}{' (Inactive)' if not x.get('active') else ''}" for x in extras[:3]]
    suffix = f", +{len(extras) - 3} more" if len(extras) > 3 else ""
    return f"Additional Plans: {', '.join(names)}{suffix}"
def build_dedicated_ip_summary_text() -> tuple[str, list[dict]]:
    plan_data = State.config_data.get("plan_renewal_data") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
    dedicated_ip = plan_data.get("dedicated_ip") if isinstance(plan_data.get("dedicated_ip"), dict) else {}
    active = bool(dedicated_ip.get("active"))
    raw_expiry = dedicated_ip.get("expiry") or "0000-00-00 00:00:00"
    servers = [s for s in (dedicated_ip.get("servers") or []) if isinstance(s, dict)]
    if not servers and dedicated_ip.get("server_ids"): servers = Account.resolve_dedicated_ip_servers(dedicated_ip.get("server_ids"), allow_network=False)
    lines = [
        f"Status: {'Active' if active else 'Inactive'}",
        f"Expiry Date: {format_plan_expiry(raw_expiry)}",
        f"Time Remaining: {format_plan_remaining(raw_expiry)}",
        ""
    ]
    if servers:
        lines.append(f"Assigned Dedicated IP Server(s) ({len(servers)}):")
        for idx, server in enumerate(servers, 1):
            location = ", ".join(p for p in (server.get("city"), server.get("country")) if p) or "Unknown Location"
            lines.append(f"{idx}. {server.get('name') or 'Unknown'} (ID: {server.get('id')})")
            lines.append(f"   IP Address: {server.get('ip') or 'N/A'}")
            lines.append(f"   Location: {location}")
            lines.append(f"   Hostname: {server.get('hostname') or 'N/A'}")
    elif active:
        lines.append("No dedicated IP server is assigned yet or cached.")
        lines.append("Click 'Refresh Plans' or assign your dedicated IP location in NordAccount.")
    else:
        lines.append("No active Dedicated IP add-on detected for this NordVPN account.")
        lines.append("If you recently purchased a Dedicated IP, click 'Refresh Plans' below.")
    return "\n".join(lines), servers
def build_all_plans_summary_text() -> str:
    plan_data = State.config_data.get("plan_renewal_data") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
    dedicated_ip = plan_data.get("dedicated_ip") if isinstance(plan_data.get("dedicated_ip"), dict) else {}
    dedicated_servers = plan_data.get("dedicated_servers") if isinstance(plan_data.get("dedicated_servers"), dict) else {}
    services = [s for s in (plan_data.get("services") or []) if isinstance(s, dict)]
    lines = [
        "=== NordVPN Core Subscription ===",
        f"Status: {'Active' if plan_data.get('active') else 'Inactive'}",
        f"Expiry Date: {format_plan_expiry(plan_data.get('expiry'))}",
        f"Time Remaining: {format_plan_remaining(plan_data.get('expiry'))}",
        "",
        "=== Dedicated IP Add-on ===",
        f"Status: {'Active' if dedicated_ip.get('active') else 'Inactive'}",
        f"Expiry Date: {format_plan_expiry(dedicated_ip.get('expiry'))}",
        f"Assigned IP(s): {', '.join((s.get('ip') or s.get('name') or str(s.get('id'))) for s in (dedicated_ip.get('servers') or []) if isinstance(s, dict)) or 'None'}",
        "",
        "=== Dedicated Servers ===",
        f"Status: {'Active' if dedicated_servers.get('active') else 'Inactive'}",
        f"Expiry Date: {format_plan_expiry(dedicated_servers.get('expiry'))}",
        "",
        "=== All Account Services ==="
    ]
    if services:
        for service in services:
            extra_servers = f" [Server IDs: {', '.join(str(x) for x in service['server_ids'])}]" if service.get("server_ids") else ""
            lines.append(f"- {service.get('name') or service.get('identifier') or 'Unknown'}: {'Active' if service.get('active') else 'Inactive'} | Expires: {format_plan_expiry(service.get('expiry'))}{extra_servers}")
    else: lines.append("No service details loaded yet. Click 'Refresh Plans' while connected to sync from NordVPN.")
    return "\n".join(lines)
def create_plan_window(title: str, size: str, min_size: tuple[int, int], height: int):
    win = tk.Toplevel()
    win.title(title)
    win.geometry(size)
    win.minsize(*min_size)
    win.resizable(True, True)
    State.center_tkinter_window(win)
    State.apply_window_icon(win, False)
    colors = State.apply_win11_theme(win)
    font_args = {"font": colors["font"]} if colors.get("font") else {}
    container = tk.Frame(win, padx=10, pady=8, bg=colors["bg"])
    container.pack(fill="both", expand=True)
    text_border = tk.Frame(container, bg=colors["border"], padx=1, pady=1)
    text_border.pack(fill="both", expand=True)
    text_inner = tk.Frame(text_border, bg=colors["card"])
    text_inner.pack(fill="both", expand=True)
    text_box = tk.Text(text_inner, wrap="word", height=height, bg=colors["card"], fg=colors["fg"], relief="flat", bd=0, highlightthickness=0, padx=8, pady=6, **font_args)
    scrollbar = Widgets.make_themed_scrollbar(text_inner, colors, text_box.yview)
    text_box.config(yscrollcommand=scrollbar.set)
    text_box.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")
    return win, colors, text_box
def view_dedicated_ip_details():
    win, colors, text_box = create_plan_window("Dedicated IP Details", "560x360", (560, 320), 14)
    window_state = {"servers": []}
    buttons = tk.Frame(win, padx=10, pady=8, bg=colors["bg"])
    buttons.pack(fill="x")
    conn_btn = State.create_accent_button(buttons, text="Connect Dedicated IP", state="disabled", colors=colors, min_width=140)
    copy_btn = State.create_button(buttons, text="Copy IP", state="disabled", colors=colors, min_width=64, primary=False)
    def render():
        summary, servers = build_dedicated_ip_summary_text()
        window_state["servers"] = servers
        text_box.config(state="normal"); text_box.delete("1.0", tk.END); text_box.insert("1.0", summary); text_box.config(state="disabled")
        plan_dip = (State.config_data.get("plan_renewal_data") or {}).get("dedicated_ip") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
        first_server = servers[0] if servers else None
        if isinstance(plan_dip, dict) and plan_dip.get("active") and isinstance(first_server, dict) and first_server.get("name"):
            tunnel_id = first_server["name"].replace(" ", "").replace("#", "")
            conn_btn.config(state="normal", command=lambda t=tunnel_id: (State.addToThread(Connection.connect_server, (t, "server"), connection=True), win.destroy()))
        else: conn_btn.config(state="disabled")
        ips = [s.get("ip") for s in servers if isinstance(s, dict) and s.get("ip")]
        if ips:
            def copy_ip(): win.clipboard_clear(); win.clipboard_append(", ".join(ips)); win.update()
            copy_btn.config(state="normal", command=copy_ip)
        else: copy_btn.config(state="disabled")
    def refresh_window():
        def run_refresh():
            Account.refresh_plan_info(force=True, quiet=False)
            if win.winfo_exists(): State.tk_root.after(0, render)
        State.addToThread(run_refresh, ())
    conn_btn.pack(side="left", fill="x", expand=True, padx=(0, 4))
    copy_btn.pack(side="left", fill="x", expand=True, padx=4)
    State.create_button(buttons, text="Refresh Plans", command=refresh_window, colors=colors, min_width=88, primary=False).pack(side="left", fill="x", expand=True, padx=4)
    State.create_button(buttons, text="Open NordVPN Dashboard", command=Settings.open_nord_dashboard, colors=colors, min_width=140, primary=False).pack(side="left", fill="x", expand=True, padx=(4, 0))
    win.bind("<Escape>", lambda _e: win.destroy())
    render()
def view_all_plans_details():
    win, colors, text_box = create_plan_window("NordVPN Account Plans", "560x400", (560, 340), 16)
    def render():
        text_box.config(state="normal"); text_box.delete("1.0", tk.END); text_box.insert("1.0", build_all_plans_summary_text()); text_box.config(state="disabled")
    def refresh_window():
        def run_refresh():
            Account.refresh_plan_info(force=True, quiet=False)
            if win.winfo_exists(): State.tk_root.after(0, render)
        State.addToThread(run_refresh, ())
    buttons = tk.Frame(win, padx=10, pady=8, bg=colors["bg"])
    buttons.pack(fill="x")
    State.create_button(buttons, text="View Dedicated IP", command=lambda: State.ui_queue.put(view_dedicated_ip_details), colors=colors, min_width=110, primary=False).pack(side="left", padx=4)
    State.create_button(buttons, text="Refresh Plans", command=refresh_window, colors=colors, min_width=88, primary=False).pack(side="left", padx=4)
    State.create_button(buttons, text="Open NordVPN Dashboard", command=Settings.open_nord_dashboard, colors=colors, min_width=140, primary=False).pack(side="left", padx=4)
    State.create_button(buttons, text="Close", command=win.destroy, colors=colors, min_width=64, primary=False).pack(side="right", padx=4)
    render()
