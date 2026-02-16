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

    RELATIVE_UNITS = {
        "Seconds": "seconds",
        "Minutes": "minutes",
        "Hours": "hours",
    }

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

        self._build_ui()
        self._center_window()
        self.title_entry.focus_set()
        self.root.bind("<Return>", lambda e: self._on_create())

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry(f"+{x}+{y}")

    def _build_ui(self):
        outer = ttk.Frame(self.root, padding=12)
        outer.grid(sticky="nsew")

        # --- Title section ---
        title_frame = ttk.LabelFrame(outer, text="Reminder", padding=10)
        title_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        title_frame.columnconfigure(1, weight=1)

        ttk.Label(title_frame, text="Title:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.title_var = tk.StringVar()
        self.title_entry = ttk.Entry(title_frame, textvariable=self.title_var, width=32)
        self.title_entry.grid(row=0, column=1, sticky="ew")

        # --- When section ---
        when_frame = ttk.LabelFrame(outer, text="When", padding=10)
        when_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        when_frame.columnconfigure(0, weight=1)

        # Mode radio buttons
        mode_row = ttk.Frame(when_frame)
        mode_row.grid(row=0, column=0, sticky="w", pady=(0, 8))
        self.mode_var = tk.StringVar(value="relative")
        ttk.Radiobutton(
            mode_row, text="In...", variable=self.mode_var,
            value="relative", command=self._toggle_mode,
        ).pack(side="left")
        ttk.Radiobutton(
            mode_row, text="At specific time", variable=self.mode_var,
            value="absolute", command=self._toggle_mode,
        ).pack(side="left", padx=(16, 0))

        # Container for both modes (same row to prevent jumping)
        self.time_container = ttk.Frame(when_frame)
        self.time_container.grid(row=1, column=0, sticky="ew")

        # Relative
        self.relative_frame = ttk.Frame(self.time_container)
        self.amount_var = tk.StringVar(value="30")
        ttk.Entry(
            self.relative_frame, textvariable=self.amount_var, width=6
        ).pack(side="left", padx=(0, 6))
        self.unit_var = tk.StringVar(value="Minutes")
        ttk.Combobox(
            self.relative_frame,
            textvariable=self.unit_var,
            values=list(self.RELATIVE_UNITS.keys()),
            state="readonly",
            width=10,
        ).pack(side="left")
        ttk.Label(self.relative_frame, text="from now").pack(side="left", padx=(6, 0))

        # Absolute
        self.absolute_frame = ttk.Frame(self.time_container)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        ttk.Entry(
            self.absolute_frame, textvariable=self.date_var, width=12
        ).pack(side="left", padx=(0, 4))
        ttk.Label(self.absolute_frame, text="at").pack(side="left", padx=(4, 4))
        self.time_var = tk.StringVar(value=datetime.now().strftime("%H:%M"))
        ttk.Entry(
            self.absolute_frame, textvariable=self.time_var, width=6
        ).pack(side="left")

        self._toggle_mode()

        # --- Alert section ---
        alert_frame = ttk.LabelFrame(outer, text="Alert before", padding=10)
        alert_frame.grid(row=2, column=0, sticky="ew", pady=(0, 12))

        self.alert_var = tk.StringVar(value="15 minutes")
        ttk.Combobox(
            alert_frame,
            textvariable=self.alert_var,
            values=list(self.ALERT_OPTIONS.keys()),
            state="readonly",
            width=20,
        ).pack(anchor="w")

        # --- Button ---
        self.btn = ttk.Button(
            outer, text="Create Reminder", command=self._on_create
        )
        self.btn.grid(row=3, column=0, pady=(0, 6), sticky="ew")

        # --- Status bar ---
        self.status_var = tk.StringVar(value="Ready — press Enter or click to create")
        status_label = ttk.Label(outer, textvariable=self.status_var, foreground="gray")
        status_label.grid(row=4, column=0, sticky="w")

    def _toggle_mode(self):
        for child in self.time_container.winfo_children():
            child.pack_forget()
        if self.mode_var.get() == "relative":
            self.relative_frame.pack(fill="x")
        else:
            self.absolute_frame.pack(fill="x")

    def _resolve_start_time(self):
        if self.mode_var.get() == "relative":
            amount = float(self.amount_var.get())
            unit = self.RELATIVE_UNITS[self.unit_var.get()]
            return datetime.now() + timedelta(**{unit: amount})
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
        except ValueError:
            if self.mode_var.get() == "relative":
                messagebox.showwarning("Invalid input", "Enter a valid number.")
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
