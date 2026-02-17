import json
import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
import tkinter.font as tkfont

import keyboard
import pystray
from PIL import Image
import win32com.client


# --- Settings ---

DEFAULT_SETTINGS = {
    "default_alert": "5 minutes",
    "default_mode": "quick",
    "quick_buttons": [15, 5, 1],
    "minimize_to_tray": True,
    "shortcuts": {
        "create": "Return",
        "paste": "Control-v",
        "quick_mode": "Alt-r",
        "absolute_mode": "Alt-s",
        "reset": "Alt-c",
        "quick_1": "Alt-1",
        "quick_2": "Alt-2",
        "quick_3": "Alt-3",
    },
    "global_hotkey": "ctrl+shift+r",
}

SHORTCUT_LABELS = {
    "create": "Create Reminder",
    "paste": "Paste from clipboard",
    "quick_mode": "Switch to Quick mode",
    "absolute_mode": "Switch to At time mode",
    "reset": "Reset timer",
    "quick_1": "Quick button 1",
    "quick_2": "Quick button 2",
    "quick_3": "Quick button 3",
}


def _settings_path():
    """Return path to settings.json, works in dev and PyInstaller mode."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "settings.json")


def load_settings():
    path = _settings_path()
    settings = json.loads(json.dumps(DEFAULT_SETTINGS))  # deep copy
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                user = json.load(f)
            for key in DEFAULT_SETTINGS:
                if key in user:
                    if isinstance(DEFAULT_SETTINGS[key], dict):
                        settings[key] = {**DEFAULT_SETTINGS[key], **user[key]}
                    else:
                        settings[key] = user[key]
        except (json.JSONDecodeError, OSError):
            pass
    return settings


def save_settings(settings):
    path = _settings_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(settings, f, indent=2)


def _get_icon_image():
    """Load the app icon as a PIL Image for the tray, or generate a fallback."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.argv[0])))
    icon_path = os.path.join(base, "icon.ico")
    if os.path.exists(icon_path):
        return Image.open(icon_path)
    # Fallback: small colored square
    img = Image.new("RGB", (64, 64), "#5458F2")
    return img


# --- GuideDashboard color palette ---
COLORS = {
    "primary_500": "#5458F2",
    "primary_600": "#3d41d9",
    "primary_700": "#2e32a8",
    "primary_50": "#ededfe",
    "primary_100": "#d4d5fc",
    "accent_500": "#E6B300",
    "accent_400": "#FFCC22",
    "accent_100": "#FFF5D1",
    "bg": "#F9FAFB",
    "card": "#FFFFFF",
    "border": "#E5E7EB",
    "text": "#111827",
    "text_secondary": "#6B7280",
    "text_muted": "#9CA3AF",
    "success": "#22C55E",
    "error": "#EF4444",
}


# --- Outlook COM ---

def create_reminder(title, start_dt, alert_minutes):
    end_dt = start_dt + timedelta(minutes=15)

    outlook = win32com.client.Dispatch("Outlook.Application")
    appt = outlook.CreateItem(1)  # 1 = olAppointmentItem

    appt.Subject = title
    appt.Start = start_dt.strftime("%Y-%m-%d %H:%M")
    appt.End = end_dt.strftime("%Y-%m-%d %H:%M")
    appt.ReminderSet = True
    appt.ReminderMinutesBeforeStart = alert_minutes
    appt.BusyStatus = 0  # 0 = olFree
    appt.MeetingStatus = 0  # 0 = olNonMeeting

    appt.Save()


# --- Options Dialog ---

class OptionsDialog(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Options")
        self.resizable(False, False)
        self.configure(bg=COLORS["bg"])
        self.transient(parent)
        self.grab_set()

        self._capturing_action = None
        self._capturing_label = None

        settings = app.settings
        self.edited_shortcuts = dict(settings["shortcuts"])

        pad = dict(padx=16, pady=(12, 0))

        # --- Defaults section ---
        def_frame = ttk.LabelFrame(self, text="  Defaults  ", style="Card.TLabelframe",
                                   padding=12)
        def_frame.grid(row=0, column=0, sticky="ew", **pad)
        def_frame.columnconfigure(1, weight=1)

        ttk.Label(def_frame, text="Default alert:").grid(row=0, column=0, sticky="w", pady=4)
        self.alert_var = tk.StringVar(value=settings["default_alert"])
        alert_combo = ttk.Combobox(def_frame, textvariable=self.alert_var,
                                   values=list(ReminderApp.ALERT_OPTIONS.keys()),
                                   state="readonly", width=18)
        alert_combo.grid(row=0, column=1, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(def_frame, text="Default mode:").grid(row=1, column=0, sticky="w", pady=4)
        mode_row = ttk.Frame(def_frame, style="Card.TFrame")
        mode_row.grid(row=1, column=1, sticky="w", padx=(8, 0), pady=4)
        self.mode_var = tk.StringVar(value=settings["default_mode"])
        ttk.Radiobutton(mode_row, text="Quick", variable=self.mode_var,
                        value="quick").pack(side="left")
        ttk.Radiobutton(mode_row, text="At time", variable=self.mode_var,
                        value="absolute").pack(side="left", padx=(12, 0))

        ttk.Label(def_frame, text="Quick buttons (min):").grid(row=2, column=0, sticky="w", pady=4)
        qb_row = ttk.Frame(def_frame, style="Card.TFrame")
        qb_row.grid(row=2, column=1, sticky="w", padx=(8, 0), pady=4)
        self.qb_vars = []
        for i, val in enumerate(settings["quick_buttons"]):
            var = tk.StringVar(value=str(val))
            self.qb_vars.append(var)
            ttk.Entry(qb_row, textvariable=var, width=5).pack(side="left", padx=(0, 6))

        # --- System Tray section ---
        tray_frame = ttk.LabelFrame(self, text="  System Tray  ", style="Card.TLabelframe",
                                    padding=12)
        tray_frame.grid(row=1, column=0, sticky="ew", **pad)
        tray_frame.columnconfigure(1, weight=1)

        self.tray_var = tk.BooleanVar(value=settings.get("minimize_to_tray", True))
        ttk.Checkbutton(tray_frame, text="Minimize to system tray on close",
                        variable=self.tray_var).grid(row=0, column=0, columnspan=2,
                                                      sticky="w", pady=4)

        ttk.Label(tray_frame, text="Global hotkey:").grid(row=1, column=0, sticky="w", pady=4)
        self.hotkey_var = tk.StringVar(value=settings.get("global_hotkey", "ctrl+shift+r"))
        ttk.Entry(tray_frame, textvariable=self.hotkey_var, width=20).grid(
            row=1, column=1, sticky="w", padx=(8, 0), pady=4)

        # --- Shortcuts section ---
        sc_frame = ttk.LabelFrame(self, text="  Keyboard Shortcuts  ",
                                  style="Card.TLabelframe", padding=12)
        sc_frame.grid(row=2, column=0, sticky="ew", **pad)
        sc_frame.columnconfigure(1, weight=1)

        self.shortcut_labels = {}
        for i, (action, label) in enumerate(SHORTCUT_LABELS.items()):
            ttk.Label(sc_frame, text=label).grid(row=i, column=0, sticky="w", pady=3)
            binding_text = self.edited_shortcuts.get(action, "")
            lbl = ttk.Label(sc_frame, text=binding_text, style="Muted.TLabel",
                            width=20, anchor="w")
            lbl.grid(row=i, column=1, sticky="w", padx=(12, 0), pady=3)
            self.shortcut_labels[action] = lbl
            btn = ttk.Button(sc_frame, text="Set", style="Ghost.TButton",
                             command=lambda a=action: self._start_capture(a))
            btn.grid(row=i, column=2, padx=(6, 0), pady=3)

        self.capture_status = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.capture_status, style="Status.TLabel").grid(
            row=3, column=0, sticky="w", padx=16, pady=(6, 0))

        # --- Buttons ---
        btn_row = ttk.Frame(self, style="Card.TFrame")
        btn_row.grid(row=4, column=0, sticky="e", padx=16, pady=12)
        btn_row.configure(style="Card.TFrame")
        ttk.Button(btn_row, text="Cancel", style="Ghost.TButton",
                   command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btn_row, text="Save", style="Primary.TButton",
                   command=self._on_save).pack(side="right")

        self.bind("<KeyPress>", self._on_keypress)

        # Center on parent
        self.update_idletasks()
        px = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{px}+{py}")

    def _start_capture(self, action):
        self._capturing_action = action
        label_text = SHORTCUT_LABELS[action]
        self.capture_status.set(f"Press a key combo for: {label_text}")
        self.shortcut_labels[action].configure(text="...")
        self.focus_set()

    def _on_keypress(self, event):
        if self._capturing_action is None:
            return

        # Build the Tk-style keysym string
        parts = []
        if event.state & 0x4:
            parts.append("Control")
        if event.state & 0x8:
            parts.append("Alt")
        if event.state & 0x1:
            parts.append("Shift")

        keysym = event.keysym
        # Ignore bare modifier keys
        if keysym in ("Control_L", "Control_R", "Alt_L", "Alt_R",
                       "Shift_L", "Shift_R", "Meta_L", "Meta_R"):
            return

        parts.append(keysym)
        combo = "-".join(parts)

        action = self._capturing_action
        self.edited_shortcuts[action] = combo
        self.shortcut_labels[action].configure(text=combo)
        self.capture_status.set(f"Set {SHORTCUT_LABELS[action]} to {combo}")
        self._capturing_action = None

    def _on_save(self):
        # Validate quick button values
        qb_values = []
        for i, var in enumerate(self.qb_vars):
            try:
                val = int(var.get())
                if val <= 0:
                    raise ValueError
                qb_values.append(val)
            except ValueError:
                messagebox.showwarning("Invalid value",
                                       f"Quick button {i + 1} must be a positive integer.",
                                       parent=self)
                return

        new_settings = {
            "default_alert": self.alert_var.get(),
            "default_mode": self.mode_var.get(),
            "quick_buttons": qb_values,
            "minimize_to_tray": self.tray_var.get(),
            "shortcuts": self.edited_shortcuts,
            "global_hotkey": self.hotkey_var.get().strip(),
        }

        save_settings(new_settings)
        self.app.apply_settings(new_settings)
        self.destroy()


# --- UI ---

class ReminderApp:
    ALERT_OPTIONS = {
        "At time of event": 0,
        "5 minutes": 5,
        "10 minutes": 10,
        "15 minutes": 15,
        "30 minutes": 30,
        "1 hour": 60,
    }

    def __init__(self, root):
        self.root = root
        self.root.title("Teams Reminder Creator")
        self.root.resizable(False, False)
        self.root.configure(bg=COLORS["bg"])

        base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.argv[0])))
        icon_path = os.path.join(base_path, "icon.ico")
        if os.path.exists(icon_path):
            self.root.iconbitmap(icon_path)

        self.settings = load_settings()

        self._setup_fonts()
        self._setup_styles()

        self.offset_minutes = 0
        self._tray_icon = None
        self._build_menu()
        self._build_ui()
        self._setup_keyboard()
        self._setup_global_hotkey()
        self._center_window()
        self.title_entry.focus_set()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_menu(self):
        pass  # menu bar removed; Options button is in the status row

    def _open_options(self):
        OptionsDialog(self.root, self)

    # --- System tray ---

    def _on_close(self):
        if self.settings.get("minimize_to_tray", True):
            self._minimize_to_tray()
        else:
            self._quit_app()

    def _minimize_to_tray(self):
        self.root.withdraw()
        if self._tray_icon is None:
            image = _get_icon_image()
            menu = pystray.Menu(
                pystray.MenuItem("Show", self._tray_show, default=True),
                pystray.MenuItem("Quit", self._tray_quit),
            )
            self._tray_icon = pystray.Icon("autoreminder", image,
                                           "Teams Reminder Creator", menu)
            threading.Thread(target=self._tray_icon.run, daemon=True).start()

    def _tray_show(self, icon=None, item=None):
        self.root.after(0, self._restore_window)

    def _restore_window(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()
        self.title_entry.focus_set()

    def _tray_quit(self, icon=None, item=None):
        self.root.after(0, self._quit_app)

    def _quit_app(self):
        if self._tray_icon is not None:
            self._tray_icon.stop()
            self._tray_icon = None
        self._remove_global_hotkey()
        self.root.destroy()

    # --- Global hotkey ---

    def _setup_global_hotkey(self):
        hotkey = self.settings.get("global_hotkey", "").strip()
        self._current_global_hotkey = hotkey
        if hotkey:
            try:
                keyboard.add_hotkey(hotkey, self._on_global_hotkey)
            except Exception:
                pass

    def _remove_global_hotkey(self):
        hotkey = getattr(self, "_current_global_hotkey", "")
        if hotkey:
            try:
                keyboard.remove_hotkey(hotkey)
            except Exception:
                pass
            self._current_global_hotkey = ""

    def _on_global_hotkey(self):
        self.root.after(0, self._restore_window)

    def _get_quick_minutes(self):
        """Build QUICK_MINUTES list from settings."""
        buttons = self.settings["quick_buttons"]
        result = []
        for i, minutes in enumerate(buttons[:3]):
            key = str(i + 1)
            label = f"+{minutes}m"
            result.append((minutes, key, label))
        return result

    def _setup_fonts(self):
        self.font_normal = tkfont.Font(family="Segoe UI", size=10)
        self.font_bold = tkfont.Font(family="Segoe UI", size=10, weight="bold")
        self.font_small = tkfont.Font(family="Segoe UI", size=9)
        self.font_heading = tkfont.Font(family="Segoe UI", size=11, weight="bold")
        self.font_offset = tkfont.Font(family="Segoe UI", size=12, weight="bold")

    def _setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        # General
        style.configure(".", font=self.font_normal, background=COLORS["bg"])

        # Card frames (LabelFrame)
        style.configure("Card.TLabelframe", background=COLORS["card"],
                        bordercolor=COLORS["border"], relief="solid", borderwidth=1)
        style.configure("Card.TLabelframe.Label", background=COLORS["card"],
                        foreground=COLORS["text_secondary"], font=self.font_small)

        # Inner frames
        style.configure("Card.TFrame", background=COLORS["card"])

        # Labels
        style.configure("TLabel", background=COLORS["card"], foreground=COLORS["text"],
                        font=self.font_normal)
        style.configure("Heading.TLabel", font=self.font_heading, foreground=COLORS["primary_500"])
        style.configure("Offset.TLabel", font=self.font_offset, foreground=COLORS["primary_700"])
        style.configure("Status.TLabel", foreground=COLORS["text_muted"], font=self.font_small,
                        background=COLORS["bg"])
        style.configure("Muted.TLabel", foreground=COLORS["text_secondary"])

        # Entry
        style.configure("TEntry", fieldbackground=COLORS["card"], bordercolor=COLORS["border"],
                        foreground=COLORS["text"], insertcolor=COLORS["text"])
        style.map("TEntry", bordercolor=[("focus", COLORS["primary_500"])])

        # Primary button (Create Reminder)
        style.configure("Primary.TButton", font=self.font_bold, foreground="white",
                        background=COLORS["primary_500"], bordercolor=COLORS["primary_500"],
                        padding=(12, 8))
        style.map("Primary.TButton",
                  background=[("active", COLORS["primary_600"]), ("pressed", COLORS["primary_700"])],
                  bordercolor=[("active", COLORS["primary_600"])])

        # Secondary button (quick-add minutes)
        style.configure("Quick.TButton", font=self.font_small, foreground=COLORS["primary_500"],
                        background=COLORS["card"], bordercolor=COLORS["border"],
                        padding=(4, 3))
        style.map("Quick.TButton",
                  background=[("active", COLORS["primary_50"])],
                  foreground=[("active", COLORS["primary_600"])],
                  bordercolor=[("active", COLORS["primary_500"])])

        # Ghost button (Paste, Reset)
        style.configure("Ghost.TButton", font=self.font_small, foreground=COLORS["text_secondary"],
                        background=COLORS["card"], bordercolor=COLORS["border"],
                        padding=(6, 4))
        style.map("Ghost.TButton",
                  background=[("active", COLORS["bg"])],
                  foreground=[("active", COLORS["text"])])

        # Accent button (Reset)
        style.configure("Accent.TButton", font=self.font_small, foreground=COLORS["accent_500"],
                        background=COLORS["accent_100"], bordercolor=COLORS["accent_500"],
                        padding=(6, 4))
        style.map("Accent.TButton",
                  background=[("active", COLORS["accent_400"])],
                  foreground=[("active", "#000000")])

        # Radiobutton
        style.configure("TRadiobutton", background=COLORS["card"], foreground=COLORS["text"],
                        font=self.font_normal, indicatorcolor=COLORS["border"])
        style.map("TRadiobutton",
                  indicatorcolor=[("selected", COLORS["primary_500"])])

        # Checkbutton
        style.configure("TCheckbutton", background=COLORS["card"], foreground=COLORS["text"],
                        font=self.font_normal, indicatorcolor=COLORS["border"])
        style.map("TCheckbutton",
                  indicatorcolor=[("selected", COLORS["primary_500"])])

        # Combobox
        style.configure("TCombobox", fieldbackground=COLORS["card"], foreground=COLORS["text"],
                        bordercolor=COLORS["border"], arrowcolor=COLORS["text_secondary"])
        style.map("TCombobox", bordercolor=[("focus", COLORS["primary_500"])])

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry(f"+{x}+{y}")

    def _bind_shortcut(self, action, callback):
        """Bind a shortcut from settings to a callback."""
        combo = self.settings["shortcuts"].get(action, "")
        if combo:
            self.root.bind(f"<{combo}>", lambda e: callback())

    def _unbind_all_shortcuts(self):
        """Remove all current shortcut bindings."""
        for action in SHORTCUT_LABELS:
            combo = self.settings["shortcuts"].get(action, "")
            if combo:
                try:
                    self.root.unbind(f"<{combo}>")
                except tk.TclError:
                    pass

    def _setup_keyboard(self):
        self._bind_shortcut("create", self._on_create)
        self._bind_shortcut("paste", self._paste_clipboard)
        self._bind_shortcut("quick_mode",
                            lambda: self.mode_var.set("quick") or self._toggle_mode())
        self._bind_shortcut("absolute_mode",
                            lambda: self.mode_var.set("absolute") or self._toggle_mode())
        self._bind_shortcut("reset", self._reset_offset)

        quick = self._get_quick_minutes()
        for i, (minutes, _key, _label) in enumerate(quick):
            action = f"quick_{i + 1}"
            self._bind_shortcut(action, lambda m=minutes: self._add_minutes(m))

        self.title_entry.bind("<Tab>", self._tab_to_time_field)
        self.btn.bind("<Tab>", lambda e: self.title_entry.focus_set())

    def _shortcut_hint(self, action):
        """Return a display string for a shortcut, e.g. 'Alt+R'."""
        combo = self.settings["shortcuts"].get(action, "")
        if not combo:
            return ""
        return combo.replace("-", "+")

    def _tab_to_time_field(self, event):
        if self.mode_var.get() == "absolute":
            self.date_entry.focus_set()
        else:
            self.alert_combo.focus_set()
        return "break"

    def _build_ui(self):
        outer = tk.Frame(self.root, bg=COLORS["bg"], padx=16, pady=12)
        outer.grid(sticky="nsew")
        self.outer_frame = outer

        shortcuts = self.settings["shortcuts"]

        # --- Title section ---
        title_frame = ttk.LabelFrame(outer, text="  Reminder  ", style="Card.TLabelframe",
                                     padding=12)
        title_frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        title_frame.columnconfigure(1, weight=1)

        ttk.Button(
            title_frame, text="Paste", style="Ghost.TButton", command=self._paste_clipboard
        ).grid(row=0, column=0, padx=(0, 8))
        self.title_var = tk.StringVar()
        self.title_entry = ttk.Entry(title_frame, textvariable=self.title_var, width=32)
        self.title_entry.grid(row=0, column=1, sticky="ew")

        # --- When section ---
        when_frame = ttk.LabelFrame(outer, text="  When  ", style="Card.TLabelframe",
                                    padding=12)
        when_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        when_frame.columnconfigure(0, weight=1)

        # Mode radio buttons
        mode_row = ttk.Frame(when_frame, style="Card.TFrame")
        mode_row.grid(row=0, column=0, sticky="w", pady=(0, 10))
        self.mode_var = tk.StringVar(value=self.settings["default_mode"])

        qm_hint = self._shortcut_hint("quick_mode")
        am_hint = self._shortcut_hint("absolute_mode")
        ttk.Radiobutton(
            mode_row, text=f"Quick  ({qm_hint})" if qm_hint else "Quick",
            variable=self.mode_var, value="quick", command=self._toggle_mode,
        ).pack(side="left")
        ttk.Radiobutton(
            mode_row, text=f"At time  ({am_hint})" if am_hint else "At time",
            variable=self.mode_var, value="absolute", command=self._toggle_mode,
        ).pack(side="left", padx=(16, 0))

        # Container for both modes
        self.time_container = ttk.Frame(when_frame, style="Card.TFrame")
        self.time_container.grid(row=1, column=0, sticky="ew")

        # Quick mode
        self.quick_frame = ttk.Frame(self.time_container, style="Card.TFrame")

        self.offset_var = tk.StringVar(value="0 min from now")
        ttk.Label(self.quick_frame, textvariable=self.offset_var,
                  style="Offset.TLabel").pack(anchor="w", pady=(0, 8))

        self.quick_btn_row = ttk.Frame(self.quick_frame, style="Card.TFrame")
        self.quick_btn_row.pack(fill="x")
        self._build_quick_buttons()

        reset_hint = self._shortcut_hint("reset")
        reset_row = ttk.Frame(self.quick_frame, style="Card.TFrame")
        reset_row.pack(fill="x", pady=(8, 0))
        ttk.Button(
            reset_row,
            text=f"Reset  ({reset_hint})" if reset_hint else "Reset",
            style="Accent.TButton",
            command=self._reset_offset,
        ).pack(side="left")

        # Absolute mode
        self.absolute_frame = ttk.Frame(self.time_container, style="Card.TFrame")
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(
            self.absolute_frame, textvariable=self.date_var, width=12
        )
        self.date_entry.pack(side="left", padx=(0, 4))
        ttk.Label(self.absolute_frame, text="at", style="Muted.TLabel").pack(
            side="left", padx=(4, 4))
        self.time_var = tk.StringVar(value=datetime.now().strftime("%H:%M"))
        self.time_entry = ttk.Entry(
            self.absolute_frame, textvariable=self.time_var, width=6
        )
        self.time_entry.pack(side="left")

        self._toggle_mode()

        # --- Alert section ---
        alert_frame = ttk.LabelFrame(outer, text="  Alert before  ", style="Card.TLabelframe",
                                     padding=12)
        alert_frame.grid(row=2, column=0, sticky="ew", pady=(0, 14))

        self.alert_var = tk.StringVar(value=self.settings["default_alert"])
        self.alert_combo = ttk.Combobox(
            alert_frame,
            textvariable=self.alert_var,
            values=list(self.ALERT_OPTIONS.keys()),
            state="readonly",
            width=20,
        )
        self.alert_combo.pack(anchor="w")

        # --- Create button ---
        create_hint = self._shortcut_hint("create")
        self.btn = ttk.Button(
            outer,
            text=f"Create Reminder  ({create_hint})" if create_hint else "Create Reminder",
            style="Primary.TButton",
            command=self._on_create,
        )
        self.btn.grid(row=3, column=0, pady=(0, 8), sticky="ew")

        # --- Status bar with Options button ---
        status_row = tk.Frame(outer, bg=COLORS["bg"])
        status_row.grid(row=4, column=0, sticky="ew")
        status_row.columnconfigure(1, weight=1)

        ttk.Button(status_row, text="Options", style="Ghost.TButton",
                   command=self._open_options).grid(row=0, column=0, sticky="w")
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(status_row, textvariable=self.status_var, style="Status.TLabel").grid(
            row=0, column=1, sticky="e", padx=(8, 0)
        )

    def _build_quick_buttons(self):
        for child in self.quick_btn_row.winfo_children():
            child.destroy()
        quick = self._get_quick_minutes()
        for i, (minutes, key, label) in enumerate(quick):
            hint = self._shortcut_hint(f"quick_{i + 1}")
            text = f"{label}  ({hint})" if hint else label
            ttk.Button(
                self.quick_btn_row, text=text, style="Quick.TButton",
                command=lambda m=minutes: self._add_minutes(m),
            ).pack(side="left", padx=(0, 6))

    def apply_settings(self, new_settings):
        """Apply new settings at runtime (called from OptionsDialog save)."""
        self._unbind_all_shortcuts()
        self._remove_global_hotkey()
        self.settings = new_settings
        self.alert_var.set(new_settings["default_alert"])
        self._build_quick_buttons()
        self._setup_keyboard()
        self._setup_global_hotkey()
        self.status_var.set("Settings saved")

    def _add_minutes(self, minutes):
        self.offset_minutes += minutes
        self._update_offset_display()

    def _reset_offset(self):
        self.offset_minutes = 0
        self._update_offset_display()
        self.status_var.set("Timer reset")

    def _update_offset_display(self):
        if self.offset_minutes >= 60:
            hours = self.offset_minutes // 60
            mins = self.offset_minutes % 60
            if mins:
                text = f"{hours}h {mins}min from now"
            else:
                text = f"{hours}h from now"
        else:
            text = f"{self.offset_minutes} min from now"
        target = datetime.now() + timedelta(minutes=self.offset_minutes)
        self.offset_var.set(f"{text}  ({target.strftime('%H:%M')})")

    def _paste_clipboard(self):
        try:
            text = self.root.clipboard_get().strip()
            if text:
                self.title_var.set(text)
                self.title_entry.icursor(tk.END)
                self.status_var.set("Pasted from clipboard")
        except tk.TclError:
            self.status_var.set("Nothing to paste")

    def _toggle_mode(self):
        for child in self.time_container.winfo_children():
            child.pack_forget()
        if self.mode_var.get() == "quick":
            self.quick_frame.pack(fill="x")
        else:
            self.absolute_frame.pack(fill="x")

    def _resolve_start_time(self):
        if self.mode_var.get() == "quick":
            if self.offset_minutes <= 0:
                raise ValueError("Add some minutes first.")
            return datetime.now() + timedelta(minutes=self.offset_minutes)
        else:
            date_str = self.date_var.get().strip()
            time_str = self.time_var.get().strip()
            return datetime.strptime(f"{date_str} {time_str}", "%Y-%m-%d %H:%M")

    def _on_create(self):
        title = self.title_var.get().strip()
        alert_minutes = self.ALERT_OPTIONS[self.alert_var.get()]

        if not title:
            messagebox.showwarning("Missing field", "Please enter a title.")
            return

        try:
            start_dt = self._resolve_start_time()
        except ValueError as e:
            if self.mode_var.get() == "quick":
                messagebox.showwarning("No time set", "Click a button to add minutes first.")
            else:
                messagebox.showwarning(
                    "Invalid date/time",
                    "Use format YYYY-MM-DD for date and HH:MM for time.",
                )
            return

        self.btn.config(state="disabled")
        self.status_var.set("Creating reminder...")
        self.root.update()

        try:
            create_reminder(title, start_dt, alert_minutes)
            self.status_var.set(
                f"Created for {start_dt.strftime('%Y-%m-%d %H:%M')}"
            )
            self.title_var.set("")
            self.offset_minutes = 0
            self._update_offset_display()
            self.title_entry.focus_set()
        except Exception as e:
            self.status_var.set("Error")
            messagebox.showerror("Error", str(e))
        finally:
            self.btn.config(state="normal")


def main():
    root = tk.Tk()
    ReminderApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
