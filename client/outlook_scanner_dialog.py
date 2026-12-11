"""Admin controls for publishing Outlook scanning by DEA employee."""
import tkinter as tk
from tkinter import ttk, messagebox

from shared import outlook_settings


class OutlookScannerDialog(tk.Toplevel):
    def __init__(self, parent, config, shared_path):
        super().__init__(parent)
        self.dea_config = config
        self.shared_path = shared_path
        self.title("Outlook Scanner by User")
        self.geometry("1100x560")
        self.minsize(900, 440)
        state = outlook_settings.load(shared_path)
        stored = state["enabled_by_employee"]
        self.enabled = {
            name: bool(stored.get(name, True))
            for name, _team in config.employees
        }
        stored_reminders = state["reminders_enabled_by_employee"]
        self.reminders_enabled = {
            name: bool(stored_reminders.get(name, True))
            for name, _team in config.employees
        }

        ttk.Label(
            self,
            text=("Click a user's Scanner or Outlook Reminder cell to switch it. Changes save immediately. "
                  "Turning reminders off clears scanner-owned Outlook reminders on that user's next scan; the email flags stay in place. "
                  "Use the all-user buttons below for bulk changes. "
                  "Common terms without comma: " + ("; ".join(config.outlook_team_terms()) or "(none)") +
                  ". Terms requiring comma: " +
                  ("; ".join(config.outlook_team_terms_require_comma()) or "(none)") + ". "
                  "Per-user names and nicknames come from the Employees sheet in DEA_Config.xlsx."),
            wraplength=850,
        ).pack(anchor="w", padx=12, pady=(12, 8))

        columns = ("employee", "enabled", "reminder", "keywords")
        self.rows = ttk.Treeview(self, columns=columns, show="headings", selectmode="extended")
        self.rows.heading("employee", text="DEA User")
        self.rows.heading("enabled", text="Scanner On/Off")
        self.rows.heading("reminder", text="Outlook Reminder On/Off")
        self.rows.heading("keywords", text="User names / nicknames from DEA_Config.xlsx")
        self.rows.column("employee", width=220, anchor="w")
        self.rows.column("enabled", width=115, anchor="center")
        self.rows.column("reminder", width=165, anchor="center")
        self.rows.column("keywords", width=540, anchor="w")
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.rows.yview)
        self.rows.configure(yscrollcommand=scroll.set)
        self.rows.bind("<Button-1>", self._click_toggle_cell)
        buttons = ttk.Frame(self)
        # Pack the bottom controls before the expanding table so Tk reserves
        # their height instead of letting the table cover them.
        buttons.pack(side="bottom", fill="x", padx=12, pady=10)
        ttk.Button(buttons, text="All Scanners On", command=lambda: self._set_all("scanner", True)).pack(side="left")
        ttk.Button(buttons, text="All Scanners Off", command=lambda: self._set_all("scanner", False)).pack(side="left", padx=(6, 0))
        ttk.Button(buttons, text="All Reminders On", command=lambda: self._set_all("reminder", True)).pack(side="left", padx=(18, 0))
        ttk.Button(buttons, text="All Reminders Off", command=lambda: self._set_all("reminder", False)).pack(side="left", padx=(6, 0))
        ttk.Button(buttons, text="Select All", command=self._select_all).pack(side="left")
        ttk.Button(buttons, text="Turn Selected On", command=lambda: self._set_selected(True)).pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="Turn Selected Off", command=lambda: self._set_selected(False)).pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="Close", command=self.destroy).pack(side="right")

        self.rows.pack(side="left", fill="both", expand=True, padx=(12, 0), pady=4)
        scroll.pack(side="left", fill="y", padx=(0, 12), pady=4)
        for name, _team in sorted(config.employees, key=lambda item: item[0].casefold()):
            self._insert_row(name)
        self.transient(parent)

    def _insert_row(self, name):
        keywords = self.dea_config.employee_outlook_keywords.get(name, [])
        values = (
            name,
            "On" if self.enabled[name] else "Off",
            "On" if self.reminders_enabled[name] else "Off",
            ", ".join(keywords) or "(no keywords configured)",
        )
        if self.rows.exists(name):
            self.rows.item(name, values=values)
        else:
            self.rows.insert("", "end", iid=name, values=values)

    def _click_toggle_cell(self, event):
        row = self.rows.identify_row(event.y)
        column = self.rows.identify_column(event.x)
        if row and column in {"#2", "#3"}:
            state_map = self.enabled if column == "#2" else self.reminders_enabled
            previous = state_map[row]
            state_map[row] = not previous
            try:
                self._save()
            except OSError as exc:
                state_map[row] = previous
                messagebox.showerror("Outlook Scanner", f"Could not publish this change:\n\n{exc}", parent=self)
            self._insert_row(row)
            return "break"

    def _select_all(self):
        self.rows.selection_set(*self.rows.get_children())

    def _set_selected(self, enabled):
        selected = self.rows.selection()
        if not selected:
            messagebox.showinfo("Outlook Scanner", "Select one or more users first, or click Select All.", parent=self)
            return
        previous = {name: self.enabled[name] for name in selected}
        for name in selected:
            self.enabled[name] = enabled
        try:
            self._save()
        except OSError as exc:
            self.enabled.update(previous)
            messagebox.showerror("Outlook Scanner", f"Could not publish these changes:\n\n{exc}", parent=self)
        for name in selected:
            self._insert_row(name)

    def _set_all(self, kind, enabled):
        state_map = self.enabled if kind == "scanner" else self.reminders_enabled
        previous = dict(state_map)
        state_map.update({name: enabled for name in state_map})
        try:
            self._save()
        except OSError as exc:
            state_map.update(previous)
            messagebox.showerror("Outlook Scanner", f"Could not publish these changes:\n\n{exc}", parent=self)
        for name in state_map:
            self._insert_row(name)

    def _save(self):
        outlook_settings.save(
            self.shared_path,
            self.dea_config,
            self.enabled,
            self.reminders_enabled,
        )
