import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
import tkinter.font as tkfont

import win32com.client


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

    QUICK_MINUTES = [
        (15, "1", "+15 min"),
        (5, "2", "+5 min"),
        (1, "3", "+1 min"),
    ]

    def __init__(self, root):
        self.root = root
        self.root.title("Teams Reminder Creator")
        self.root.resizable(False, False)
        self.root.configure(bg=COLORS["bg"])

        base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.argv[0])))
        icon_path = os.path.join(base_path, "icon.ico")
        if os.path.exists(icon_path):
            self.root.iconbitmap(icon_path)

        self._setup_fonts()
        self._setup_styles()

        self.offset_minutes = 0
        self._build_ui()
        self._setup_keyboard()
        self._center_window()
        self.title_entry.focus_set()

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
                        padding=(8, 5))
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

    def _setup_keyboard(self):
        self.root.bind("<Return>", lambda e: self._on_create())
        self.root.bind("<Control-v>", lambda e: self._paste_clipboard())
        self.root.bind("<Alt-r>", lambda e: self.mode_var.set("quick") or self._toggle_mode())
        self.root.bind("<Alt-s>", lambda e: self.mode_var.set("absolute") or self._toggle_mode())
        self.root.bind("<Alt-c>", lambda e: self._reset_offset())

        for minutes, key, _label in self.QUICK_MINUTES:
            self.root.bind(f"<Alt-Key-{key}>", lambda e, m=minutes: self._add_minutes(m))

        self.title_entry.bind("<Tab>", self._tab_to_time_field)
        self.btn.bind("<Tab>", lambda e: self.title_entry.focus_set())

    def _tab_to_time_field(self, event):
        if self.mode_var.get() == "absolute":
            self.date_entry.focus_set()
        else:
            self.alert_combo.focus_set()
        return "break"

    def _build_ui(self):
        outer = tk.Frame(self.root, bg=COLORS["bg"], padx=16, pady=12)
        outer.grid(sticky="nsew")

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
        self.mode_var = tk.StringVar(value="quick")
        ttk.Radiobutton(
            mode_row, text="Quick  (Alt+R)", variable=self.mode_var,
            value="quick", command=self._toggle_mode,
        ).pack(side="left")
        ttk.Radiobutton(
            mode_row, text="At time  (Alt+S)", variable=self.mode_var,
            value="absolute", command=self._toggle_mode,
        ).pack(side="left", padx=(16, 0))

        # Container for both modes
        self.time_container = ttk.Frame(when_frame, style="Card.TFrame")
        self.time_container.grid(row=1, column=0, sticky="ew")

        # Quick mode
        self.quick_frame = ttk.Frame(self.time_container, style="Card.TFrame")

        self.offset_var = tk.StringVar(value="0 min from now")
        ttk.Label(self.quick_frame, textvariable=self.offset_var,
                  style="Offset.TLabel").pack(anchor="w", pady=(0, 8))

        btn_row = ttk.Frame(self.quick_frame, style="Card.TFrame")
        btn_row.pack(fill="x")
        for minutes, key, label in self.QUICK_MINUTES:
            ttk.Button(
                btn_row, text=f"{label}  (Alt+{key})", style="Quick.TButton",
                command=lambda m=minutes: self._add_minutes(m),
            ).pack(side="left", padx=(0, 6))

        reset_row = ttk.Frame(self.quick_frame, style="Card.TFrame")
        reset_row.pack(fill="x", pady=(8, 0))
        ttk.Button(
            reset_row, text="Reset  (Alt+C)", style="Accent.TButton",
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

        self.alert_var = tk.StringVar(value="15 minutes")
        self.alert_combo = ttk.Combobox(
            alert_frame,
            textvariable=self.alert_var,
            values=list(self.ALERT_OPTIONS.keys()),
            state="readonly",
            width=20,
        )
        self.alert_combo.pack(anchor="w")

        # --- Create button ---
        self.btn = ttk.Button(
            outer, text="Create Reminder  (Enter)", style="Primary.TButton",
            command=self._on_create,
        )
        self.btn.grid(row=3, column=0, pady=(0, 8), sticky="ew")

        # --- Status bar ---
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(outer, textvariable=self.status_var, style="Status.TLabel").grid(
            row=4, column=0, sticky="w"
        )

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
