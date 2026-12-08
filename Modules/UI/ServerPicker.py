"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import typing
import datetime
import tkinter as tk
from Modules.UI import Widgets
from Modules.Network import Connection
from Modules.Core import State, ServerCache, Account
messagebox = State.messagebox

# Variables
search_index_cache = {"raw_ref": None, "key": None, "items": None}

# Runtime
def get_server_flags(server: dict) -> tuple[bool, bool, bool, set]:
    has_wg, has_tcp, has_udp = False, False, False
    for tech in (server.get("technologies") or []):
        if not isinstance(tech, dict): continue
        pivot = tech.get("pivot")
        if isinstance(pivot, dict) and (pivot.get("status") or "online") != "online": continue
        tech_id = tech.get("id")
        if tech_id == 35 and not has_wg:
            meta = tech.get("metadata")
            if isinstance(meta, list):
                for item in meta:
                    if isinstance(item, dict) and item.get("value"): has_wg = True; break
        elif tech_id in (5, 17, 45): has_tcp = True
        elif tech_id in (3, 15, 42): has_udp = True
    group_ids = {g.get("id") for g in (server.get("groups") or []) if isinstance(g, dict) and g.get("id") is not None}
    return has_wg, has_tcp, has_udp, group_ids
def server_matches_protocol(current_protocol: str, has_wg: bool, has_tcp: bool, has_udp: bool, group_ids: set) -> bool:
    if current_protocol == "openvpn_tcp": return has_tcp
    if current_protocol == "openvpn_udp": return has_udp
    if current_protocol == "openvpn": return has_tcp or has_udp
    if current_protocol == "wireguard": return has_wg or (17 in group_ids and (has_tcp or has_udp))
    return has_wg or has_tcp or has_udp
def make_server_leaf(server: dict) -> dict:
    name = server["name"]
    return {"label": name, "tunnel_id": name.replace(" ", "").replace("#", ""), "exact_mode": "server", "children": None}
def build_city_children(city_raw: str, city_servers: list) -> list[dict]:
    if not State.check_asn_server_list(): return [{"label": "Auto", "tunnel_id": city_raw, "exact_mode": "city", "children": None}] + [make_server_leaf(s) for s in city_servers]
    asn_groups = {}
    was_loaded = State.cached_asn_data["loaded"]
    before_len = len(State.server_asn_map)
    for server in city_servers:
        asn_name = ServerCache.get_asn_name_from_ip(server.get("station")) or "Unknown ASN"
        asn_groups.setdefault(asn_name, []).append(make_server_leaf(server))
    if State.cached_asn_data["loaded"] and not was_loaded:
        if len(State.server_asn_map) > before_len:
            try: State.write_json_atomic(os.path.join(State.app_data_path, "NordServerASNMap.json"), State.server_asn_map)
            except Exception: pass
        ServerCache.unload_asn_index()
    nodes = [{"label": "Auto", "tunnel_id": city_raw, "exact_mode": "city", "children": None}]
    for asn_name in sorted(asn_groups.keys()):
        nodes.append({"label": asn_name, "tunnel_id": f"{city_raw}|||{asn_name}", "exact_mode": "asn", "children": [{"label": "Auto", "tunnel_id": f"{city_raw}|||{asn_name}", "exact_mode": "asn", "children": None}] + asn_groups[asn_name]})
    return nodes
def build_country_children(country_servers: list, country_name: str) -> list[dict]:
    cities = {}
    for server in country_servers:
        _, city_name = ServerCache.get_server_location(server)
        city_label = city_name + (" - Virtual" if ServerCache.get_if_virtual_location(server) else "")
        if city_label not in cities: cities[city_label] = (city_name, [])
        cities[city_label][1].append(server)
    nodes = [{"label": "Auto", "tunnel_id": country_name, "exact_mode": "country", "children": None}]
    for city_label in sorted(cities.keys()):
        city_raw, city_servers = cities[city_label]
        nodes.append({"label": city_label, "tunnel_id": city_raw, "exact_mode": "city", "children": None, "children_fn": lambda cr=city_raw, cs=city_servers: build_city_children(cr, cs)})
    return nodes
def build_specialty_children(specialty_buckets: dict, group_key: str) -> list[dict]:
    nodes = [{"label": "Auto", "tunnel_id": group_key, "exact_mode": "group", "children": None}]
    if group_key == "dedicated_ip":
        dip_ids = set(Account.get_dedicated_ip_server_ids())
        if dip_ids:
            seen_dip = set()
            for country_list in specialty_buckets["dedicated_ip"].values():
                for server in country_list:
                    if server.get("id") in dip_ids and server.get("id") not in seen_dip:
                        seen_dip.add(server.get("id"))
                        nodes.append({"label": f"My Dedicated IP — {server['name']}", "tunnel_id": server["name"].replace(" ", "").replace("#", ""), "exact_mode": "server", "children": None})
            plan_dip = (State.config_data.get("plan_renewal_data") or {}).get("dedicated_ip") if isinstance(State.config_data.get("plan_renewal_data"), dict) else {}
            for server in ((plan_dip.get("servers") or []) if isinstance(plan_dip, dict) else []):
                if isinstance(server, dict) and server.get("id") in dip_ids and server.get("id") not in seen_dip and server.get("name"):
                    seen_dip.add(server.get("id"))
                    nodes.append({"label": f"My Dedicated IP — {server['name']}", "tunnel_id": server["name"].replace(" ", "").replace("#", ""), "exact_mode": "server", "children": None})
    for country_name in sorted(specialty_buckets[group_key].keys()):
        nodes.append({"label": country_name, "tunnel_id": f"{group_key}|||{country_name}", "exact_mode": "group", "children": None, "children_fn": lambda gk=group_key, cn=country_name: [{"label": "Auto", "tunnel_id": f"{gk}|||{cn}", "exact_mode": "group", "children": None}] + [make_server_leaf(s) for s in specialty_buckets[gk].get(cn, [])]})
    return nodes
def build_lazy_server_nodes(raw_servers: list) -> list[dict]:
    active_group_id = State.nord_server_groups.get(State.config_data.get("server_group") or "all", (None, None))[1]
    current_protocol = (State.config_data.get("protocol") or "auto").lower()
    country_buckets = {}
    spec_items = [(group_key, group_id) for group_key, (_, group_id) in State.nord_server_groups.items() if group_id is not None]
    specialty_buckets = {group_key: {} for group_key, _ in spec_items}
    for server in (raw_servers or []):
        if not isinstance(server, dict) or server.get("status") != "online": continue
        name = server.get("name")
        if not isinstance(name, str) or not name: continue
        has_wg, has_tcp, has_udp, group_ids = get_server_flags(server)
        if not (has_wg or has_tcp or has_udp): continue
        country_name, _ = ServerCache.get_server_location(server)
        if not country_name: continue
        for group_key, group_id in spec_items:
            if group_id in group_ids: specialty_buckets[group_key].setdefault(country_name, []).append(server)
        if server_matches_protocol(current_protocol, has_wg, has_tcp, has_udp, group_ids) and (active_group_id is None or active_group_id in group_ids):
            country_buckets.setdefault(country_name, []).append(server)
    has_raw = bool(raw_servers)
    def build_specialty_root() -> list[dict]:
        nodes = [{"label": "All Servers", "tunnel_id": "auto", "exact_mode": None, "children": None}]
        for group_key in sorted((k for k, (_, gid) in State.nord_server_groups.items() if gid is not None and (specialty_buckets.get(k) if has_raw else k != "obfuscated")), key=lambda k: State.nord_server_groups[k][0]):
            nodes.append({"label": State.nord_server_groups[group_key][0], "tunnel_id": group_key, "exact_mode": "group", "children": None, "children_fn": lambda gk=group_key: build_specialty_children(specialty_buckets, gk)})
        return nodes
    root_nodes = [{"label": "Auto", "tunnel_id": "auto", "exact_mode": None, "children": None}, {"label": "Specialty Groups", "tunnel_id": "auto", "exact_mode": None, "children": None, "children_fn": build_specialty_root}]
    for country_name in sorted(country_buckets.keys()):
        country_list = country_buckets[country_name]
        root_nodes.append({"label": country_name, "tunnel_id": country_name, "exact_mode": "country", "children": None, "children_fn": lambda cn=country_name, cl=country_list: build_country_children(cl, cn)})
    return root_nodes
def build_server_search_index(raw_servers: list) -> list[dict]:
    active_group_id = State.nord_server_groups.get(State.config_data.get("server_group") or "all", (None, None))[1]
    current_protocol = (State.config_data.get("protocol") or "auto").lower()
    use_asn = State.check_asn_server_list()
    raw_len = len(raw_servers) if isinstance(raw_servers, list) else 0
    cache_key = (raw_len, State.server_cache_mem.get("mtime"), active_group_id, current_protocol, use_asn, len(State.server_asn_map) if use_asn else 0)
    if raw_servers is search_index_cache["raw_ref"] and search_index_cache["key"] == cache_key and search_index_cache["items"] is not None: return search_index_cache["items"]
    entries = [{"label": "Auto", "title": "Auto", "tunnel_id": "auto", "exact_mode": None, "kind": 0, "load": 0, "match_keys": {"auto"}, "search_text": "auto recommended fastest"}]
    spec_items, seen_groups = [], set()
    for group_key, (group_label, group_id) in State.nord_server_groups.items():
        if group_id is not None:
            group_low = group_label.lower()
            spec_items.append((group_key, group_label, group_key.lower(), group_low, group_id))
            if not raw_servers and group_key != "obfuscated":
                seen_groups.add(group_key)
                entries.append({"label": f"{group_label} (Specialty Group)", "title": group_label, "tunnel_id": group_key, "exact_mode": "group", "kind": 1, "load": 0, "match_keys": {group_key.lower(), group_low}, "search_text": f"{group_low} {group_key.lower()} specialty group"})
    spec_gid_set = set(ServerCache.specialty_group_ids)
    seen_group_countries, seen_countries, seen_cities, seen_server_ids = set(), set(), set(), set()
    get_loc, is_virtual_fn, asn_map = ServerCache.get_server_location, ServerCache.get_if_virtual_location, State.server_asn_map
    for server in (raw_servers or []):
        if not isinstance(server, dict) or server.get("status") != "online": continue
        name = server.get("name")
        if not isinstance(name, str) or not name: continue
        has_wg, has_tcp, has_udp, group_ids = get_server_flags(server)
        if not (has_wg or has_tcp or has_udp): continue
        country_name, city_name = get_loc(server)
        if not country_name: continue
        country_low = country_name.lower()
        for group_key, group_label, key_low, label_low, group_id in spec_items:
            if group_id in group_ids:
                if group_key not in seen_groups:
                    seen_groups.add(group_key)
                    entries.append({"label": f"{group_label} (Specialty Group)", "title": group_label, "tunnel_id": group_key, "exact_mode": "group", "kind": 1, "load": 0, "match_keys": {key_low, label_low}, "search_text": f"{label_low} {key_low} specialty group"})
                gc_key = (group_key, country_name)
                if gc_key not in seen_group_countries:
                    seen_group_countries.add(gc_key)
                    entries.append({"label": f"{group_label} — {country_name} (Specialty)", "title": country_name, "tunnel_id": f"{group_key}|||{country_name}", "exact_mode": "group", "kind": 1, "load": 0, "match_keys": {f"{label_low} {country_low}", f"{key_low} {country_low}"}, "search_text": f"{label_low} {key_low} {country_low} specialty"})
        passes_active = server_matches_protocol(current_protocol, has_wg, has_tcp, has_udp, group_ids) and (active_group_id is None or active_group_id in group_ids)
        if not passes_active and not (group_ids & spec_gid_set): continue
        city_disp = f"{city_name} - Virtual" if is_virtual_fn(server) else city_name
        city_low = city_name.lower()
        if passes_active:
            if country_name not in seen_countries:
                seen_countries.add(country_name)
                entries.append({"label": f"{country_name} (Country)", "title": country_name, "tunnel_id": country_name, "exact_mode": "country", "kind": 1, "load": 0, "match_keys": {country_low}, "search_text": f"{country_low} country"})
            city_key = (country_name, city_disp)
            if city_name and city_key not in seen_cities:
                seen_cities.add(city_key)
                cdisp_low = city_disp.lower()
                entries.append({"label": f"{city_disp}, {country_name} (City)", "title": city_disp, "tunnel_id": city_name, "exact_mode": "city", "kind": 1, "load": 0, "match_keys": {city_low, cdisp_low}, "search_text": f"{cdisp_low} {city_low} {country_low} city"})
        tunnel_id = name.replace(" ", "").replace("#", "")
        if tunnel_id in seen_server_ids: continue
        seen_server_ids.add(tunnel_id)
        hostname = server.get("hostname") or ""
        short_host = hostname.split(".", 1)[0] if hostname else ""
        load_raw = server.get("load")
        load_val = int(load_raw or 0) if isinstance(load_raw, (int, float)) else 0
        asn_name = (asn_map.get(server.get("station") or "") or "") if use_asn else ""
        name_low, tid_low, host_low, shost_low = name.lower(), tunnel_id.lower(), hostname.lower(), short_host.lower()
        match_keys = {k for k in (name_low, tid_low, shost_low, host_low, city_low, country_low) if k}
        entries.append({"label": f"{name} — {city_disp}, {country_name} ({load_val}%)", "title": name, "tunnel_id": tunnel_id, "exact_mode": "server", "kind": 2, "load": load_val, "match_keys": match_keys, "search_text": f"{name_low} {tid_low} {host_low} {city_disp.lower()} {country_low} {str(asn_name).lower()}"})
    if isinstance(raw_servers, list): search_index_cache.update({"raw_ref": raw_servers, "key": cache_key, "items": entries})
    return entries
def flatten_server_dict(data: typing.Union[list, dict], prefix: str="") -> list[dict]:
    entries = []
    if type(data) is list:
        for label, tunnel_id, exact_mode in data:
            full_label = f"{prefix} — {label}" if prefix else label
            match_keys = {k for k in (str(label).lower(), str(tunnel_id or "").lower()) if k}
            entries.append({"label": full_label, "title": label, "tunnel_id": tunnel_id, "exact_mode": exact_mode, "kind": 2, "load": 0, "match_keys": match_keys, "search_text": f"{full_label} {tunnel_id or ''}".lower()})
    elif type(data) is dict:
        for key, val in data.items():
            sub_prefix = f"{prefix} {key}".strip() if prefix else str(key)
            entries.extend(flatten_server_dict(val, sub_prefix))
    return entries
def search_server_entries(entries: list[dict], query: str, limit: int=40) -> list[dict]:
    normalized = (query or "").strip().lower()
    if not normalized: return entries[:limit]
    tokens = [t for t in normalized.split() if t]
    matched = []
    for entry in entries:
        search_text = entry.get("search_text") or ""
        if all(t in search_text for t in tokens):
            match_keys = entry.get("match_keys") or set()
            tier = 0 if normalized in match_keys else (1 if any(k.startswith(normalized) for k in match_keys) else 2)
            matched.append(((tier, entry.get("kind", 2), entry.get("load", 0), (entry.get("label") or "").lower()), entry))
    matched.sort(key=lambda x: x[0])
    return [x[1] for x in matched[:limit]]

class ServerPickerWindow:
    def __init__(self, message: str, raw_servers: list, server_dictionary, is_cache_mode: bool):
        self.message = message
        self.raw_servers = raw_servers
        self.server_dictionary = server_dictionary
        self.is_cache_mode = is_cache_mode
        self.selected = {"title": None, "tunnel_id": None, "exact_mode": None}
        self.result = None
        self.search_index_cache = None
        self.search_results = []
        self.rows = []
        self.active_popup = None
        self.debounce_id = None
        self.win = tk.Toplevel()
        self.win.title("Select NordVPN Server")
        self.win.geometry("360x160")
        self.win.resizable(False, False)
        self.win.attributes("-topmost", True)
        State.center_tkinter_window(self.win)
        State.apply_window_icon(self.win, False)
        self.colors = State.apply_win11_theme(self.win)
        self.font_args = {"font": self.colors["font"]} if self.colors.get("font") else {}
        self.build_widgets()
    def build_widgets(self):
        colors, font_args, win = self.colors, self.font_args, self.win
        tk.Label(win, textvariable=tk.StringVar(value=self.message), anchor="w", padx=10, pady=8, bg=colors["bg"], fg=colors["fg"], **font_args).pack(fill="x")
        search_frame = tk.Frame(win, padx=10, pady=2, bg=colors["bg"])
        search_frame.pack(fill="x")
        tk.Label(search_frame, text="Search:", anchor="w", bg=colors["bg"], fg=colors["fg"], **font_args).pack(side="left", padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_entry = tk.Entry(search_frame, textvariable=self.search_var, width=32, bg=colors["card"], fg=colors["fg"], insertbackground=colors["fg"], relief="flat", highlightthickness=1, highlightbackground=colors["border"], highlightcolor=colors["accent"], **font_args)
        self.search_entry.pack(side="left", fill="x", expand=True)
        tk.Button(search_frame, text="✕", width=2, relief="flat", bd=0, takefocus=0, bg=colors["bg"], fg=colors["muted"], activebackground=colors["btn_hover"], activeforeground=colors["fg"], command=lambda: self.search_var.set("")).pack(side="left", padx=(2, 0))
        self.results_frame = tk.Frame(win, padx=10, pady=4, bg=colors["bg"])
        results_box = tk.Frame(self.results_frame, bg=colors["border"], padx=1, pady=1)
        results_box.pack(fill="both", expand=True)
        results_inner = tk.Frame(results_box, bg=colors["card"])
        results_inner.pack(fill="both", expand=True)
        self.results_list = tk.Listbox(results_inner, height=8, width=48, exportselection=False, bg=colors["card"], fg=colors["fg"], selectbackground=colors["sel_bg"], selectforeground=colors["sel_fg"], relief="flat", bd=0, highlightthickness=0, activestyle="none", **font_args)
        results_scroll = Widgets.make_themed_scrollbar(results_inner, colors, self.results_list.yview)
        self.results_list.config(yscrollcommand=results_scroll.set)
        self.results_list.pack(side="left", fill="both", expand=True)
        results_scroll.pack(side="right", fill="y")
        self.rows_frame = tk.Frame(win, padx=10, bg=colors["bg"])
        self.rows_frame.pack(fill="x")
        self.btn_frame = tk.Frame(win, bg=colors["bg"])
        self.btn_frame.pack(side="bottom", pady=8)
        State.create_accent_button(self.btn_frame, text="Confirm", command=self.confirm, colors=colors, min_width=92).pack(side="left", padx=6)
        State.create_button(self.btn_frame, text="Cancel", command=self.cancel, colors=colors, min_width=92, primary=False).pack(side="left", padx=6)
        win.bind("<Button-1>", lambda e: (self.close_popup() if self.active_popup is not None and not str(e.widget).startswith(str(self.active_popup)) and not isinstance(e.widget, (tk.Button, State.FluentAccentButton)) else None), add="+")
        self.results_list.bind("<<ListboxSelect>>", self.apply_listbox_selection)
        self.results_list.bind("<Double-Button-1>", lambda e: (self.apply_listbox_selection(e), self.confirm()))
        self.results_list.bind("<Return>", self.confirm)
        self.search_entry.bind("<Return>", self.confirm)
        self.search_entry.bind("<Down>", lambda e: (self.results_list.focus_set() if self.search_results else None))
        win.bind("<Escape>", lambda e: (self.search_var.set("") if self.search_var.get().strip() else self.cancel()))
        self.search_var.trace_add("write", self.on_search_change)
        win.protocol("WM_DELETE_WINDOW", self.cancel)
    def close_popup(self):
        popup = self.active_popup
        self.active_popup = None
        if popup is not None:
            try:
                if popup.winfo_exists(): popup.destroy()
            except Exception: pass
    def reflow(self):
        self.win.update_idletasks()
        self.win.geometry("")
    def ensure_search_index(self):
        if self.search_index_cache is None:
            self.search_index_cache = build_server_search_index(self.raw_servers) if self.is_cache_mode else flatten_server_dict(self.server_dictionary)
        return self.search_index_cache
    def apply_listbox_selection(self, _event=None):
        sel = self.results_list.curselection()
        if sel and 0 <= sel[0] < len(self.search_results):
            item = self.search_results[sel[0]]
            self.selected.update({"title": item["title"], "tunnel_id": item["tunnel_id"], "exact_mode": item["exact_mode"]})
        else: self.selected.update({"title": None, "tunnel_id": None, "exact_mode": None})
    def run_search(self, query: str):
        self.debounce_id = None
        if not self.win.winfo_exists(): return
        self.close_popup()
        self.rows_frame.pack_forget()
        if not self.results_frame.winfo_manager(): self.results_frame.pack(fill="both", expand=True, before=self.btn_frame)
        matches = search_server_entries(self.ensure_search_index(), query, limit=40)
        self.search_results.clear()
        self.search_results.extend(matches)
        self.results_list.delete(0, tk.END)
        if matches:
            for item in matches: self.results_list.insert(tk.END, item["label"])
            self.results_list.selection_set(0)
            self.results_list.activate(0)
            self.apply_listbox_selection()
        else:
            self.results_list.insert(tk.END, "(No matching servers)")
            self.selected.update({"title": None, "tunnel_id": None, "exact_mode": None})
        self.reflow()
    def on_search_change(self, *_):
        if self.debounce_id is not None:
            try: self.win.after_cancel(self.debounce_id)
            except Exception: pass
            self.debounce_id = None
        query = self.search_var.get().strip()
        if not query:
            self.results_frame.pack_forget()
            if not self.rows_frame.winfo_manager(): self.rows_frame.pack(fill="x", before=self.btn_frame)
            last_row = next((r["committed"] for r in reversed(self.rows) if r.get("committed")), None)
            if last_row: self.selected.update(last_row)
            else: self.selected.update({"title": None, "tunnel_id": None, "exact_mode": None})
            self.reflow()
            return
        self.debounce_id = self.win.after(100, lambda q_val=query: self.run_search(q_val))
    def reset_row(self, index: int, children: list):
        self.close_popup()
        for row in self.rows[index:]: row["frame"].destroy()
        del self.rows[index:]
        if index > 0 and self.rows[index - 1].get("committed"): self.selected.update(self.rows[index - 1]["committed"])
        else: self.selected.update({"title": None, "tunnel_id": None, "exact_mode": None})
        self.add_row(children)
    def pick_node(self, node: dict, index: int):
        self.close_popup()
        for row in self.rows[index + 1:]: row["frame"].destroy()
        del self.rows[index + 1:]
        self.rows[index]["btn"].config(text=node["label"], fg=self.colors["fg"], bg=self.colors["card"])
        committed = {"title": node["label"], "tunnel_id": node["tunnel_id"], "exact_mode": node["exact_mode"]}
        self.rows[index]["committed"] = committed
        self.selected.update(committed)
        next_ch = node.get("children")
        if next_ch is None and callable(node.get("children_fn")):
            next_ch = node["children_fn"]()
            node["children"] = next_ch
        if next_ch: self.add_row(next_ch)
        else: self.reflow()
    def show_dropdown(self, button: tk.Button, children: list, row_idx: int):
        self.close_popup()
        if not children: return
        colors, win = self.colors, self.win
        popup = tk.Toplevel(win)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        self.active_popup = popup
        outer = tk.Frame(popup, bg=colors["border"], padx=1, pady=1)
        outer.pack(fill="both", expand=True)
        inner = tk.Frame(outer, bg=colors["card"])
        inner.pack(fill="both", expand=True)
        visible_rows = min(12, max(1, len(children)))
        listbox = tk.Listbox(inner, height=visible_rows, exportselection=False, bg=colors["card"], fg=colors["fg"], selectbackground=colors["sel_bg"], selectforeground=colors["sel_fg"], relief="flat", bd=0, highlightthickness=0, activestyle="none", **self.font_args)
        for node in children: listbox.insert(tk.END, node["label"])
        listbox.pack(side="left", fill="both", expand=True)
        if len(children) > 12:
            scrollbar = Widgets.make_themed_scrollbar(inner, colors, listbox.yview)
            listbox.config(yscrollcommand=scrollbar.set)
            scrollbar.pack(side="right", fill="y")
        popup.update_idletasks()
        pop_w = max(button.winfo_width(), min(listbox.winfo_reqwidth() + (12 if len(children) > 12 else 4), 420), 240)
        pop_h = max(popup.winfo_reqheight(), 28)
        screen_w, screen_h = win.winfo_screenwidth(), win.winfo_screenheight()
        pos_x = max(4, min(button.winfo_rootx(), screen_w - pop_w - 4))
        y_below = button.winfo_rooty() + button.winfo_height()
        pos_y = y_below if y_below + pop_h <= screen_h - 24 else max(4, button.winfo_rooty() - pop_h)
        popup.geometry(f"{pop_w}x{pop_h}+{pos_x}+{pos_y}")
        def pick_index(idx: int):
            if 0 <= idx < len(children): self.pick_node(children[idx], row_idx)
        def on_motion(event):
            idx = listbox.nearest(event.y)
            if 0 <= idx < len(children):
                listbox.selection_clear(0, tk.END)
                listbox.selection_set(idx)
                listbox.activate(idx)
        def on_wheel(event):
            if getattr(event, "delta", 0):
                step = (-1 if event.delta > 0 else 1) * max(1, abs(int(event.delta)) // 120)
                listbox.yview_scroll(step, "units")
            return "break"
        def on_focus_out(_event):
            def check_focus():
                if self.active_popup is not popup or not popup.winfo_exists(): return
                try:
                    focused_widget = win.focus_get()
                    if focused_widget is None or not str(focused_widget).startswith(str(popup)): self.close_popup()
                except Exception: self.close_popup()
            try: popup.after(15, check_focus)
            except Exception: pass
        listbox.bind("<Motion>", on_motion)
        listbox.bind("<ButtonRelease-1>", lambda e: pick_index(listbox.nearest(e.y)) if 0 <= e.y <= listbox.winfo_height() else None)
        listbox.bind("<MouseWheel>", on_wheel)
        listbox.bind("<Return>", lambda _e: pick_index(listbox.curselection()[0]) if listbox.curselection() else None)
        listbox.bind("<Escape>", lambda _e: self.close_popup())
        popup.bind("<FocusOut>", on_focus_out)
        listbox.focus_set()
    def add_row(self, children: list):
        colors = self.colors
        frame = tk.Frame(self.rows_frame, bg=colors["bg"])
        frame.pack(fill="x", pady=2)
        row_idx = len(self.rows)
        btn = State.create_button(frame, text="Select Option", colors=colors, min_width=300, primary=False, anchor="w", fg=colors["muted"])
        btn.pack(side="left")
        tk.Button(frame, text="✕", width=2, relief="flat", bd=0, takefocus=0, bg=colors["bg"], fg=colors["muted"], activebackground=colors["btn_hover"], activeforeground=colors["fg"], command=lambda i=row_idx, ch=children: self.reset_row(i, ch)).pack(side="left", padx=(2, 0))
        btn.config(command=lambda b=btn, ch=children, i=row_idx: self.show_dropdown(b, ch, i))
        self.rows.append({"frame": frame, "btn": btn, "committed": None})
        self.reflow()
    @staticmethod
    def format_items(data: typing.Union[list, dict], root: bool=True):
        nodes = []
        if type(data) is list:
            for label, tunnel_id, exact_mode in data: nodes.append({"label": label, "tunnel_id": tunnel_id, "exact_mode": exact_mode, "children": None})
        elif type(data) is dict:
            for key in sorted(data.keys(), key=lambda x: ("\0" if x.lower() == "auto" else ("\x01" if x == "Specialty Groups" else x))):
                val = data[key]
                if key.lower() == "auto":
                    for label, tunnel, exact in val: nodes.append({"label": label, "tunnel_id": tunnel if tunnel else label, "exact_mode": exact, "children": None})
                    continue
                if type(val) is list: info = val[0]
                elif type(val) is dict: info = val.get("Auto", [("Auto", key, "country")])[0]
                chi = ServerPickerWindow.format_items(val, root=False)
                nodes.append({"label": key, "tunnel_id": info[1], "exact_mode": info[2], "children": chi if chi else None})
        return nodes
    def confirm(self, _event=None):
        self.close_popup()
        if self.debounce_id is not None:
            try: self.win.after_cancel(self.debounce_id)
            except Exception: pass
            self.debounce_id = None
            query_now = self.search_var.get().strip()
            if query_now: self.run_search(query_now)
        if self.selected["tunnel_id"] != None: self.result = dict(self.selected)
        self.win.destroy()
    def cancel(self, _event=None):
        self.close_popup()
        self.win.destroy()
    def show(self, initial_nodes: list) -> typing.Union[None, dict]:
        self.add_row(initial_nodes)
        self.reflow()
        self.search_entry.focus_set()
        self.win.grab_set()
        self.win.wait_window()
        return self.result

def select_server_list(message: str="Please select a server!", servers: list=None) -> typing.Union[None, dict]:
    if servers is None:
        raw_servers = ServerCache.load_cached_servers()
        if not raw_servers: return None
        try:
            if State.check_asn_server_list(): ServerCache.load_server_asn_map()
            initial_nodes = build_lazy_server_nodes(raw_servers)
            return ServerPickerWindow(message, raw_servers, None, True).show(initial_nodes)
        finally:
            search_index_cache.update({"raw_ref": None, "key": None, "items": None})
            ServerCache.unload_server_cache()
    initial_nodes = ServerPickerWindow.format_items(servers)
    return ServerPickerWindow(message, [], servers, False).show(initial_nodes)
def connect_selected_server_button():
    selected_server = select_server_list("Please select a server to connect to!")
    if not selected_server: return
    State.addToThread(Connection.connect_server, (selected_server["tunnel_id"], selected_server["exact_mode"]), connection=True)
    State.update_tray()
def connect_history_server_button():
    generated_servers = {}
    if not isinstance(State.config_data.get("server_history"), list): State.config_data["server_history"] = []
    for server in list(State.config_data.get("server_history") or []):
        if not isinstance(server, dict): continue
        country, city, server_name, date = server.get("country"), server.get("city"), server.get("name"), server.get("time")
        if not country or not city or not isinstance(server_name, str) or not server_name or not isinstance(date, (int, float)): continue
        try: dt = datetime.datetime.fromtimestamp(date).astimezone()
        except Exception: continue
        day = State.convert_to_local(dt).strftime("%Y-%m-%d")
        time_hm = State.convert_to_local(dt).strftime("%H:%M")
        if day not in generated_servers: generated_servers[day] = {}
        if time_hm not in generated_servers[day]: generated_servers[day][time_hm] = []
        generated_servers[day][time_hm].insert(0, (f"{server_name} ({city}, {country})", server_name.replace(" ", "").replace("#", ""), "server"))
    selected_server = select_server_list("Please select a server from history to connect to!", servers=generated_servers)
    if not selected_server: return
    State.addToThread(Connection.connect_server, (selected_server["tunnel_id"], selected_server["exact_mode"]), connection=True)
    State.update_tray()
def tkinter_clear_servers_history():
    try:
        if messagebox.askyesno("Clear Server Connected History", "Are you sure you want to clear the server connected history? This cannot be undone."):
            State.config_data["server_history"] = None
            State.save_configuration()
            State.update_tray()
            State.successMessageBox("Successfully cleared server connected history!", "NordWireConnect")
    except Exception as e: State.errorMessage(f"Unable to clear server connected history: {State.trace(e)}")
def clear_server_connected_history(): State.tk_root.after(0, tkinter_clear_servers_history)
