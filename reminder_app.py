import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta

import win32com.client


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
        (1, "1", "+1 min"),
        (5, "2", "+5 min"),
        (15, "3", "+15 min"),
        (30, "4", "+30 min"),
        (60, "5", "+1 hour"),
    ]

    def __init__(self, root):
        self.root = root
        self.root.title("Teams Reminder Creator")
        self.root.resizable(False, False)

        style = ttk.Style()
        style.theme_use("vista" if "vista" in style.theme_names() else "clam")

        base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.argv[0])))
        icon_path = os.path.join(base_path, "icon.ico")
        if os.path.exists(icon_path):
            self.root.iconbitmap(icon_path)

        self.offset_minutes = 0
        self._build_ui()
        self._setup_keyboard()
        self._center_window()
        self.title_entry.focus_set()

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
        outer = ttk.Frame(self.root, padding=12)
        outer.grid(sticky="nsew")

        # --- Title section ---
        title_frame = ttk.LabelFrame(outer, text="Reminder", padding=10)
        title_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        title_frame.columnconfigure(1, weight=1)

        ttk.Label(title_frame, text="Title:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.title_var = tk.StringVar()
        self.title_entry = ttk.Entry(title_frame, textvariable=self.title_var, width=28)
        self.title_entry.grid(row=0, column=1, sticky="ew")

        ttk.Button(
            title_frame, text="Paste", width=6, command=self._paste_clipboard
        ).grid(row=0, column=2, padx=(6, 0))

        # --- When section ---
        when_frame = ttk.LabelFrame(outer, text="When", padding=10)
        when_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        when_frame.columnconfigure(0, weight=1)

        # Mode radio buttons
        mode_row = ttk.Frame(when_frame)
        mode_row.grid(row=0, column=0, sticky="w", pady=(0, 8))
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
        self.time_container = ttk.Frame(when_frame)
        self.time_container.grid(row=1, column=0, sticky="ew")

        # Quick mode: offset display + add-minute buttons
        self.quick_frame = ttk.Frame(self.time_container)

        self.offset_var = tk.StringVar(value="0 min from now")
        ttk.Label(self.quick_frame, textvariable=self.offset_var, font=("", 10, "bold")).pack(
            anchor="w", pady=(0, 6)
        )

        btn_row = ttk.Frame(self.quick_frame)
        btn_row.pack(fill="x")
        for minutes, key, label in self.QUICK_MINUTES:
            ttk.Button(
                btn_row, text=f"{label}  (Alt+{key})",
                command=lambda m=minutes: self._add_minutes(m),
            ).pack(side="left", padx=(0, 4))

        reset_row = ttk.Frame(self.quick_frame)
        reset_row.pack(fill="x", pady=(6, 0))
        ttk.Button(
            reset_row, text="Reset  (Alt+C)", command=self._reset_offset,
        ).pack(side="left")

        # Absolute mode
        self.absolute_frame = ttk.Frame(self.time_container)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(
            self.absolute_frame, textvariable=self.date_var, width=12
        )
        self.date_entry.pack(side="left", padx=(0, 4))
        ttk.Label(self.absolute_frame, text="at").pack(side="left", padx=(4, 4))
        self.time_var = tk.StringVar(value=datetime.now().strftime("%H:%M"))
        self.time_entry = ttk.Entry(
            self.absolute_frame, textvariable=self.time_var, width=6
        )
        self.time_entry.pack(side="left")

        self._toggle_mode()

        # --- Alert section ---
        alert_frame = ttk.LabelFrame(outer, text="Alert before", padding=10)
        alert_frame.grid(row=2, column=0, sticky="ew", pady=(0, 12))

        self.alert_var = tk.StringVar(value="15 minutes")
        self.alert_combo = ttk.Combobox(
            alert_frame,
            textvariable=self.alert_var,
            values=list(self.ALERT_OPTIONS.keys()),
            state="readonly",
            width=20,
        )
        self.alert_combo.pack(anchor="w")

        # --- Button ---
        self.btn = ttk.Button(
            outer, text="Create Reminder  (Enter)", command=self._on_create
        )
        self.btn.grid(row=3, column=0, pady=(0, 6), sticky="ew")

        # --- Status bar ---
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(outer, textvariable=self.status_var, foreground="gray").grid(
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
