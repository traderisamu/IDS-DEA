"""Per-PC Outlook scanner settings available from the main DEA window."""
import tkinter as tk

from client.experimental import experimental_banner
from tkinter import ttk, messagebox

from client import local_settings as LS
from client import outlook_control as OUTLOOK
from shared import outlook_settings


class OutlookPreferencesDialog(tk.Toplevel):
    def __init__(self, parent, employee_name, config, shared_path):
        super().__init__(parent)
        self.employee_name = employee_name
        self.title("Outlook Scanner Settings (Experimental)")
        self.geometry("600x540")
        self.resizable(False, False)

        preferences = LS.get_outlook_preferences()
        status = outlook_settings.load(shared_path)["enabled_by_employee"].get(employee_name, True)
        keywords = config.employee_outlook_keywords.get(employee_name, [])
        smtp = config.employee_outlook_smtp.get(employee_name, [])
        mailbox = OUTLOOK.current_mailbox()
        experimental_banner(
            self, "Do not rely on this blindly. The scanner can miss emails or flag the wrong ones. "
                  "Keep checking your Inbox and job folders yourself; treat the flags as a helper, "
                  "not a guarantee.",
        ).pack(fill="x", padx=16, pady=(12, 0))
        ttk.Label(
            self,
            text=("Flagged threads stay flagged, even after you reply, until you mark the to-do "
                  "as done; clearing the flag will not stop it. The scanner only reads mail "
                  "Outlook has downloaded (for older mail, set Account Settings > Mail to keep "
                  "offline = All)."),
            wraplength=560, foreground="#444",
        ).pack(fill="x", padx=18, pady=(8, 0))
        outer = ttk.Frame(self, padding=16)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=f"Outlook Scanner (Experimental) — {employee_name}",
                  font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(
            outer,
            text=("Lookback applies to this PC. Keywords and email addresses are "
                  "managed in DEA_Config.xlsx. The DEA "
                  "administrator controls whether your scanner is enabled."),
            wraplength=550,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 16))
        ttk.Label(
            outer,
            text="Admin switch: " + ("On" if status else "Off"),
            foreground="#2e7d32" if status else "#9b1c1c",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 8))
        ttk.Label(outer, text="Scanner activity: " + OUTLOOK.status_label()).grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(0, 8)
        )

        ttk.Label(outer, text="Look back (days):").grid(row=4, column=0, sticky="w", pady=5)
        self.days_value = tk.StringVar(value=str(preferences["lookback_days"]))
        spin_row = ttk.Frame(outer)
        spin_row.grid(row=4, column=1, sticky="w", padx=(10, 0), pady=5)
        tk.Spinbox(spin_row, from_=1, to=3650, width=8, textvariable=self.days_value).pack(side="left")
        ttk.Label(spin_row, text="Scan every (minutes):").pack(side="left", padx=(24, 6))
        self.interval_value = tk.StringVar(value=str(preferences["scan_interval_minutes"]))
        tk.Spinbox(spin_row, from_=5, to=1440, increment=5, width=8,
                   textvariable=self.interval_value).pack(side="left")

        ttk.Label(
            outer,
            text=("Detected Outlook SMTP address: " + mailbox) if mailbox else
                 "Detected Outlook SMTP address: available after the scanner's next scan",
            foreground="#444",
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(3, 0))
        ttk.Label(outer, text="SMTP addresses from DEA_Config.xlsx:").grid(
            row=6, column=0, columnspan=2, sticky="w", pady=(10, 3)
        )
        ttk.Label(outer, text=", ".join(smtp) or "Not set (Outlook account is detected automatically).",
                  wraplength=560, foreground="#444").grid(row=7, column=0, columnspan=2, sticky="w")
        keyword_text = ", ".join(keywords) or "No keywords set for your DEA user."
        ttk.Label(outer, text="Your names / nicknames from DEA_Config.xlsx:").grid(
            row=8, column=0, columnspan=2, sticky="w", pady=(10, 3)
        )
        ttk.Label(outer, text=keyword_text, wraplength=560, foreground="#444").grid(
            row=9, column=0, columnspan=2, sticky="w"
        )
        ttk.Label(
            outer,
            text="An admin can edit names and nicknames in the Employees sheet, then Refresh Config.",
            wraplength=560,
            foreground="#666",
        ).grid(row=10, column=0, columnspan=2, sticky="w", pady=(3, 0))

        error_value = tk.StringVar(value="")
        ttk.Label(outer, textvariable=error_value, foreground="#9b1c1c").grid(
            row=11, column=0, columnspan=2, sticky="w", pady=(8, 0)
        )
        buttons = ttk.Frame(outer)
        buttons.grid(row=12, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text="Save", command=lambda: self._save(error_value)).pack(side="left", padx=4)
        ttk.Button(buttons, text="Close", command=self.destroy).pack(side="left", padx=4)
        outer.columnconfigure(1, weight=1)
        self.transient(parent)

    def _save(self, error_value):
        try:
            days = int(self.days_value.get().strip())
            if not 1 <= days <= 3650:
                raise ValueError("Lookback must be between 1 and 3650 days.")
            minutes = int(self.interval_value.get().strip())
            if not 5 <= minutes <= 1440:
                raise ValueError("Scan interval must be between 5 and 1440 minutes.")
            LS.set_outlook_preferences(days, scan_interval_minutes=minutes)
        except (OSError, ValueError, TypeError) as exc:
            error_value.set(str(exc) or "Settings could not be saved.")
            return
        messagebox.showinfo(
            "Outlook Scanner",
            "Your per-PC Outlook settings are saved. They take effect on the next scan.",
            parent=self,
        )
        self.destroy()
