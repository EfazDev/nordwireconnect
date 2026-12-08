"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import tkinter as tk
from Modules.Core import State

# Runtime
class FluentScrollbar(tk.Canvas):
    def __init__(self, parent, colors: dict, command):
        super().__init__(parent, width=10, bg=colors["card"], bd=0, highlightthickness=0, takefocus=0)
        self._cmd = command
        self._first = 0.0
        self._last = 1.0
        self._hover = False
        self._dragging = False
        self._drag_y = 0
        self._drag_first = 0.0
        self._thumb_top = 0
        self._thumb_bot = 0
        self._avail = 1
        self._th = 1
        self._thumb = "#5A5A5A" if colors["dark"] else "#B8B8B8"
        self._thumb_active = "#7A7A7A" if colors["dark"] else "#8E8E8E"
        self.bind("<Configure>", self._redraw)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<Button-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_drag)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<MouseWheel>", self._on_wheel)
    def _set_hover(self, state: bool):
        self._hover = state
        self._redraw()
    def set(self, first, last):
        try: f, l = max(0.0, min(1.0, float(first))), max(0.0, min(1.0, float(last)))
        except Exception: return
        self._first = f
        self._last = max(f, l)
        self._redraw()
    def _redraw(self, _event=None):
        self.delete("all")
        height = self.winfo_height()
        width = self.winfo_width()
        if height <= 4 or (self._first <= 0.0 and self._last >= 1.0): return
        pad_x, pad_y = 2, 2
        x1 = pad_x
        x2 = max(x1 + 4, width - pad_x)
        avail = max(1, height - pad_y * 2)
        span = self._last - self._first
        thumb_h = max(24, min(avail, int(span * avail)))
        max_top = max(0, avail - thumb_h)
        denom = max(1e-9, 1.0 - span)
        top = pad_y + int(min(1.0, max(0.0, self._first / denom)) * max_top)
        bot = min(height - pad_y, top + thumb_h)
        self._thumb_top, self._thumb_bot, self._avail, self._th = top, bot, avail, thumb_h
        color = self._thumb_active if (self._hover or self._dragging) else self._thumb
        track_width = x2 - x1
        if bot - top > track_width:
            radius = track_width / 2.0
            self.create_oval(x1, top, x2, top + track_width, fill=color, outline="")
            self.create_rectangle(x1, top + radius, x2, bot - radius, fill=color, outline="")
            self.create_oval(x1, bot - track_width, x2, bot, fill=color, outline="")
        else:
            self.create_rectangle(x1, top, x2, bot, fill=color, outline="")
    def _on_press(self, event):
        if self._first <= 0.0 and self._last >= 1.0: return
        if self._thumb_top <= event.y <= self._thumb_bot:
            self._dragging = True
            self._drag_y = event.y
            self._drag_first = self._first
            self._redraw()
        elif self._cmd:
            span = self._last - self._first
            avail = max(1, self._avail - self._th)
            ratio = max(0.0, min(1.0, (event.y - 2 - self._th / 2.0) / avail))
            new_first = max(0.0, min(1.0 - span, ratio * (1.0 - span)))
            self._cmd("moveto", new_first)
            self._dragging = True
            self._drag_y = event.y
            self._drag_first = new_first
    def _on_drag(self, event):
        if not self._dragging or not self._cmd: return
        span = self._last - self._first
        track = max(1, self._avail - self._th)
        delta_fraction = ((event.y - self._drag_y) / track) * (1.0 - span)
        self._cmd("moveto", max(0.0, min(1.0 - span, self._drag_first + delta_fraction)))
    def _on_release(self, _event):
        if self._dragging:
            self._dragging = False
            self._redraw()
    def _on_wheel(self, event):
        if self._cmd and getattr(event, "delta", 0):
            step = (-1 if event.delta > 0 else 1) * max(1, abs(int(event.delta)) // 120)
            self._cmd("scroll", step, "units")
        return "break"
def make_themed_scrollbar(parent, colors: dict, command): return FluentScrollbar(parent, colors, command)
class FluentSimpleDialog:
    @staticmethod
    def prompt_input(title: str="", prompt: str="", initialvalue=None, show: str=None, is_int: bool=False, minvalue=None, maxvalue=None):
        win = tk.Toplevel()
        win.title(str(title or "Input"))
        win.resizable(False, False)
        win.attributes("-topmost", True)
        State.apply_window_icon(win, False)
        colors = State.apply_win11_theme(win)
        font_args = {"font": colors["font"]} if colors.get("font") else {}
        result = {"value": None}
        container = tk.Frame(win, padx=14, pady=12, bg=colors["bg"])
        container.pack(fill="both", expand=True)
        tk.Label(container, text=str(prompt or ""), anchor="w", justify="left", wraplength=380, bg=colors["bg"], fg=colors["fg"], **font_args).pack(fill="x", pady=(0, 8))
        var = tk.StringVar(value="" if initialvalue is None else str(initialvalue))
        entry_kw = {"textvariable": var, "width": 46, "bg": colors["card"], "fg": colors["fg"], "insertbackground": colors["fg"], "relief": "flat", "bd": 0, "highlightthickness": 1, "highlightbackground": colors["border"], "highlightcolor": colors["accent"], **font_args}
        if show: entry_kw["show"] = show
        entry = tk.Entry(container, **entry_kw)
        entry.pack(fill="x", ipady=4)
        error_label = tk.Label(container, text="", anchor="w", justify="left", wraplength=380, bg=colors["bg"], fg="#FF6B6B" if colors["dark"] else "#C42B1C", **font_args)
        buttons = tk.Frame(container, bg=colors["bg"])
        buttons.pack(fill="x", pady=(10, 0))
        def submit(_event=None):
            raw = var.get()
            if is_int:
                try: val = int(raw.strip())
                except Exception:
                    error_label.config(text="Please enter a valid whole number.")
                    if not error_label.winfo_manager(): error_label.pack(fill="x", before=buttons, pady=(6, 0))
                    win.geometry("")
                    return
                if minvalue is not None and val < minvalue:
                    error_label.config(text=f"Value must be at least {minvalue}.")
                    if not error_label.winfo_manager(): error_label.pack(fill="x", before=buttons, pady=(6, 0))
                    win.geometry("")
                    return
                if maxvalue is not None and val > maxvalue:
                    error_label.config(text=f"Value must be at most {maxvalue}.")
                    if not error_label.winfo_manager(): error_label.pack(fill="x", before=buttons, pady=(6, 0))
                    win.geometry("")
                    return
                result["value"] = val
            else: result["value"] = raw
            win.destroy()
        def cancel(_event=None): win.destroy()
        State.create_button(buttons, text="Cancel", command=cancel, colors=colors, min_width=88, primary=False).pack(side="right", padx=(6, 0))
        State.create_accent_button(buttons, text="OK", command=submit, colors=colors, min_width=88).pack(side="right")
        win.bind("<Return>", submit)
        win.bind("<Escape>", cancel)
        win.protocol("WM_DELETE_WINDOW", cancel)
        State.center_tkinter_window(win)
        entry.focus_set()
        if initialvalue is not None:
            entry.select_range(0, tk.END)
            entry.icursor(tk.END)
        win.grab_set()
        win.wait_window()
        return result["value"]
    @staticmethod
    def askstring(title: str="", prompt: str="", initialvalue=None, show: str=None, **_):
        return FluentSimpleDialog.prompt_input(title=title, prompt=prompt, initialvalue=initialvalue, show=show, is_int=False)
    @staticmethod
    def askinteger(title: str="", prompt: str="", initialvalue=None, minvalue=None, maxvalue=None, **_):
        return FluentSimpleDialog.prompt_input(title=title, prompt=prompt, initialvalue=initialvalue, is_int=True, minvalue=minvalue, maxvalue=maxvalue)
simpledialog = FluentSimpleDialog
