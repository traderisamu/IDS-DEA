"""Admin: publish recurring Outlook To-Do items to DEA users.

Each item is saved into the shared outlook_team_scanner.json; every user's
Outlook Scanner creates it as a recurring Outlook task (normal importance)
on its next scan, updates it when edited here and removes it when deleted."""
import datetime as dt
import tkinter as tk
import uuid
from tkinter import ttk, messagebox

from shared import outlook_settings

_WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")


def describe_recurrence(rec):
    kind, n = rec["type"], rec["interval"]
    if kind == "daily":
        return "Every day" if n == 1 else f"Every {n} days"
    if kind == "weekly":
        days = ", ".join(_WEEKDAYS[d] for d in rec["weekdays"])
        return (f"Weekly on {days}" if n == 1 else f"Every {n} weeks on {days}")
    return (f"Monthly on day {rec['day_of_month']}" if n == 1
            else f"Every {n} months on day {rec['day_of_month']}")


class RecurringTodoDialog(tk.Toplevel):
    def __init__(self, parent, config, shared_path):
        super().__init__(parent)
        self.dea_config = config
        self.shared_path = shared_path
        self.title("Recurring To-Dos (Outlook)")
        self.geometry("860x420")
        self.minsize(700, 320)
        self.todos = outlook_settings.load(shared_path)["recurring_todos"]

        ttk.Label(
            self,
            text=("Recurring To-Dos are created in each selected user's Outlook Tasks / To-Do list "
                  "(normal importance, no priority flag) on that user's next Outlook scan. "
                  "Editing replaces the Outlook task; deleting here removes it."),
            wraplength=820,
        ).pack(anchor="w", padx=12, pady=(12, 6))

        buttons = ttk.Frame(self)
        buttons.pack(side="bottom", fill="x", padx=12, pady=10)
        ttk.Button(buttons, text="Add...", command=self._add).pack(side="left")
        ttk.Button(buttons, text="Edit...", command=self._edit).pack(side="left", padx=6)
        ttk.Button(buttons, text="Delete", command=self._delete).pack(side="left")
        ttk.Button(buttons, text="Close", command=self.destroy).pack(side="right")

        columns = ("title", "repeats", "start", "users")
        self.tree = ttk.Treeview(self, columns=columns, show="headings", selectmode="browse")
        for key, text, width in (("title", "To-Do", 300), ("repeats", "Repeats", 230),
                                 ("start", "Starts", 90), ("users", "Users", 200)):
            self.tree.heading(key, text=text)
            self.tree.column(key, width=width, anchor="w")
        self.tree.pack(fill="both", expand=True, padx=12, pady=4)
        self.tree.bind("<Double-Button-1>", lambda e: self._edit())
        self._refresh()
        self.transient(parent)

    def _refresh(self):
        self.tree.delete(*self.tree.get_children())
        for todo in self.todos:
            users = "All users" if todo["users"] == ["*"] else ", ".join(todo["users"])
            self.tree.insert("", "end", iid=todo["id"], values=(
                todo["title"], describe_recurrence(todo["recurrence"]),
                todo["start_date"] or "today", users))

    def _selected(self):
        sel = self.tree.selection()
        return next((t for t in self.todos if sel and t["id"] == sel[0]), None)

    def _publish(self, todos):
        try:
            outlook_settings.save(
                self.shared_path, self.dea_config,
                {n: bool(v) for n, v in outlook_settings.load(self.shared_path)
                 ["enabled_by_employee"].items()},
                recurring_todos=todos)
        except OSError as exc:
            messagebox.showerror("Recurring To-Dos", f"Could not publish this change:\n\n{exc}",
                                 parent=self)
            return False
        self.todos = outlook_settings.load(self.shared_path)["recurring_todos"]
        self._refresh()
        return True

    def _add(self):
        todo = _TodoEditor(self, self.dea_config, None).result
        if todo:
            self._publish([*self.todos, todo])

    def _edit(self):
        current = self._selected()
        if current is None:
            messagebox.showinfo("Recurring To-Dos", "Select a To-Do first.", parent=self)
            return
        todo = _TodoEditor(self, self.dea_config, current).result
        if todo:
            self._publish([todo if t["id"] == todo["id"] else t for t in self.todos])

    def _delete(self):
        current = self._selected()
        if current is None:
            messagebox.showinfo("Recurring To-Dos", "Select a To-Do first.", parent=self)
            return
        if messagebox.askyesno(
                "Recurring To-Dos",
                f"Delete \"{current['title']}\"?\n\nIt is removed from each user's Outlook "
                "on their next scan.", parent=self):
            self._publish([t for t in self.todos if t["id"] != current["id"]])


class _TodoEditor(tk.Toplevel):
    """Modal add/edit form; `.result` is the normalized dict or None."""

    def __init__(self, parent, config, todo):
        super().__init__(parent)
        self.result = None
        self.title("Edit Recurring To-Do" if todo else "Add Recurring To-Do")
        self.resizable(False, False)
        todo = todo or {"id": uuid.uuid4().hex, "title": "", "notes": "", "users": ["*"],
                        "start_date": dt.date.today().isoformat(),
                        "recurrence": {"type": "weekly", "interval": 1,
                                       "weekdays": [0], "day_of_month": 1}}
        self._id = todo["id"]
        rec = todo["recurrence"]
        pad = {"padx": 12, "pady": 4}
        frame = ttk.Frame(self, padding=8)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="To-Do:").grid(row=0, column=0, sticky="w", **pad)
        self.title_var = tk.StringVar(value=todo["title"])
        ttk.Entry(frame, textvariable=self.title_var, width=56).grid(
            row=0, column=1, columnspan=3, sticky="w", **pad)

        ttk.Label(frame, text="Notes:").grid(row=1, column=0, sticky="nw", **pad)
        self.notes = tk.Text(frame, width=56, height=3, wrap="word")
        self.notes.insert("1.0", todo["notes"])
        self.notes.grid(row=1, column=1, columnspan=3, sticky="w", **pad)

        ttk.Label(frame, text="Repeats:").grid(row=2, column=0, sticky="w", **pad)
        self.type_var = tk.StringVar(value=rec["type"])
        type_box = ttk.Combobox(frame, textvariable=self.type_var, state="readonly", width=10,
                                values=outlook_settings.RECURRENCE_TYPES)
        type_box.grid(row=2, column=1, sticky="w", **pad)
        every = ttk.Frame(frame)
        every.grid(row=2, column=2, columnspan=2, sticky="w", **pad)
        ttk.Label(every, text="every").pack(side="left")
        self.interval_var = tk.StringVar(value=str(rec["interval"]))
        tk.Spinbox(every, from_=1, to=99, width=4, textvariable=self.interval_var).pack(
            side="left", padx=6)
        self.unit_label = ttk.Label(every, text="week(s)")
        self.unit_label.pack(side="left")

        self.days_frame = ttk.Frame(frame)
        self.days_frame.grid(row=3, column=1, columnspan=3, sticky="w", **pad)
        self.day_vars = []
        for index, name in enumerate(_WEEKDAYS):
            var = tk.BooleanVar(value=index in rec["weekdays"])
            ttk.Checkbutton(self.days_frame, text=name, variable=var).pack(side="left", padx=2)
            self.day_vars.append(var)
        self.dom_frame = ttk.Frame(frame)
        self.dom_frame.grid(row=3, column=1, columnspan=3, sticky="w", **pad)
        ttk.Label(self.dom_frame, text="on day of month").pack(side="left")
        self.dom_var = tk.StringVar(value=str(rec["day_of_month"]))
        tk.Spinbox(self.dom_frame, from_=1, to=31, width=4, textvariable=self.dom_var).pack(
            side="left", padx=6)

        ttk.Label(frame, text="Starts (YYYY-MM-DD):").grid(row=4, column=0, sticky="w", **pad)
        self.start_var = tk.StringVar(value=todo["start_date"])
        ttk.Entry(frame, textvariable=self.start_var, width=14).grid(
            row=4, column=1, sticky="w", **pad)

        ttk.Label(frame, text="Users:").grid(row=5, column=0, sticky="nw", **pad)
        self.all_var = tk.BooleanVar(value=todo["users"] == ["*"])
        ttk.Checkbutton(frame, text="All users", variable=self.all_var,
                        command=self._sync_users).grid(row=5, column=1, sticky="w", **pad)
        self.users_list = tk.Listbox(frame, selectmode="extended", height=6, width=40,
                                     exportselection=False)
        names = sorted((n for n, _team in config.employees), key=str.casefold)
        for name in names:
            self.users_list.insert("end", name)
            if name in todo["users"]:
                self.users_list.selection_set("end")
        self.users_list.grid(row=6, column=1, columnspan=3, sticky="w", **pad)

        self.error = tk.StringVar()
        ttk.Label(frame, textvariable=self.error, foreground="#9b1c1c").grid(
            row=7, column=0, columnspan=4, sticky="w", **pad)
        row = ttk.Frame(frame)
        row.grid(row=8, column=0, columnspan=4, sticky="e", **pad)
        ttk.Button(row, text="Save", command=self._save).pack(side="left")
        ttk.Button(row, text="Cancel", command=self.destroy).pack(side="left", padx=6)

        type_box.bind("<<ComboboxSelected>>", lambda e: self._sync_type())
        self._sync_type()
        self._sync_users()
        self.transient(parent)
        self.grab_set()
        parent.wait_window(self)

    def _sync_type(self):
        kind = self.type_var.get()
        self.unit_label.config(text={"daily": "day(s)", "weekly": "week(s)",
                                     "monthly": "month(s)"}[kind])
        if kind == "weekly":
            self.dom_frame.grid_remove()
            self.days_frame.grid()
        elif kind == "monthly":
            self.days_frame.grid_remove()
            self.dom_frame.grid()
        else:
            self.days_frame.grid_remove()
            self.dom_frame.grid_remove()

    def _sync_users(self):
        self.users_list.config(state="disabled" if self.all_var.get() else "normal")

    def _save(self):
        title = self.title_var.get().strip()
        if not title:
            self.error.set("Enter the To-Do text.")
            return
        start = self.start_var.get().strip()
        try:
            dt.date.fromisoformat(start)
        except ValueError:
            self.error.set("Start date must look like 2026-12-01.")
            return
        try:
            interval = int(self.interval_var.get())
            day_of_month = int(self.dom_var.get())
        except ValueError:
            self.error.set("Interval and day of month must be numbers.")
            return
        kind = self.type_var.get()
        weekdays = [i for i, var in enumerate(self.day_vars) if var.get()]
        if kind == "weekly" and not weekdays:
            self.error.set("Pick at least one weekday.")
            return
        if self.all_var.get():
            users = ["*"]
        else:
            users = [self.users_list.get(i) for i in self.users_list.curselection()]
            if not users:
                self.error.set("Pick at least one user, or tick All users.")
                return
        self.result = outlook_settings.normalize_recurring_todo({
            "id": self._id, "title": title, "notes": self.notes.get("1.0", "end").strip(),
            "start_date": start, "users": users,
            "recurrence": {"type": kind, "interval": interval, "weekdays": weekdays,
                           "day_of_month": day_of_month},
        })
        self.destroy()
