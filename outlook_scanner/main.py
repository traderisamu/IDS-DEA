from __future__ import annotations

import logging
import json
import os
import queue
import sys
import threading
import time
import uuid
import tkinter as tk
from datetime import datetime
from tkinter import messagebox, ttk
from typing import Any

import pystray
from PIL import Image, ImageDraw

from outlook_scanner import (
    OutlookUnavailable,
    review_flag_candidates,
    scan_open_conversations,
)
from settings_store import (
    consume_control_command,
    data_directory,
    dea_scanner_profile,
    load_tracked_flags,
    load_settings,
    remove_tracked_flags,
    save_settings,
    scan_interval_minutes,
    set_start_with_windows,
    settings_path,
    status_path,
)

def _scan_interval_ms() -> int:
    """Delay to the next automatic scan; configured per PC in DEA."""
    return scan_interval_minutes() * 60 * 1000


def _configure_logging() -> logging.Logger:
    logger = logging.getLogger("outlook_team_scanner")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        log_path = data_directory() / "scanner.log"
        handler = logging.FileHandler(log_path, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        logger.addHandler(handler)
    return logger


def _make_icon_image() -> Image.Image:
    image = Image.new("RGB", (64, 64), (38, 92, 150))
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((7, 12, 57, 52), radius=6, fill=(250, 250, 250))
    draw.polygon([(8, 15), (32, 34), (56, 15)], fill=(38, 92, 150))
    draw.line([(9, 49), (25, 34)], fill=(38, 92, 150), width=3)
    draw.line([(55, 49), (39, 34)], fill=(38, 92, 150), width=3)
    return image


class OutlookTeamScanner:
    def __init__(self) -> None:
        self.logger = _configure_logging()
        self.settings = load_settings()
        if self.settings["start_with_windows"]:
            try:
                set_start_with_windows(True)
            except Exception as exc:
                self.logger.error("startup_registration_update_failed error_type=%s", type(exc).__name__)
        self.events: queue.Queue[Any] = queue.Queue()
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.title("Outlook Team Scanner")
        self.root.protocol("WM_DELETE_WINDOW", self.root.withdraw)

        self.paused = False
        self.scan_in_progress = False
        self.current_mailbox = ""
        self.status = "Ready. Scanning starts shortly."
        self.settings_window: tk.Toplevel | None = None
        self.window_status: tk.StringVar | None = None
        self.review_window: tk.Toplevel | None = None
        self.review_tree: ttk.Treeview | None = None
        self.review_status: tk.StringVar | None = None
        self.review_rows: dict[str, dict[str, Any]] = {}
        self.review_busy = False

        menu = pystray.Menu(
            pystray.MenuItem(lambda item: self.status, None, enabled=False),
            pystray.MenuItem("Open settings", lambda icon, item: self.events.put("settings")),
            pystray.MenuItem("Review flagged messages", lambda icon, item: self.events.put("review")),
            pystray.MenuItem("Scan now", lambda icon, item: self.events.put("scan")),
            pystray.MenuItem(
                lambda item: "Resume scanning" if self.paused else "Pause scanning",
                lambda icon, item: self.events.put("toggle_pause"),
            ),
            pystray.MenuItem("Exit", lambda icon, item: self.events.put("quit")),
        )
        self.icon = pystray.Icon(
            "Outlook Team Scanner",
            _make_icon_image(),
            "Outlook Team Scanner",
            menu,
        )

    def run(self, show_window: bool = True) -> None:
        # DEA owns the system-tray controls for packaged/hidden operation.
        # Keep the standalone scanner icon only when its own settings window
        # is explicitly requested.
        if show_window:
            tray_thread = threading.Thread(target=self.icon.run, name="tray-icon", daemon=True)
            tray_thread.start()
        self._write_status_file()
        self.root.after(250, self._process_events)
        self.root.after(15000, self._heartbeat_status)
        if show_window:
            self.root.after(100, self._open_settings)
        self.root.after(1000, self._start_scan)
        self.root.after(_scan_interval_ms(), self._timer_scan)
        self.root.mainloop()

    def _update_status(self, text: str) -> None:
        self.status = text
        self._write_status_file()
        try:
            self.icon.title = "Outlook Team Scanner â€” " + text[:90]
            self.icon.update_menu()
        except Exception:
            pass
        if self.window_status is not None:
            try:
                self.window_status.set(text)
            except tk.TclError:
                pass

    def _heartbeat_status(self) -> None:
        self._write_status_file()
        self.root.after(15000, self._heartbeat_status)

    def _write_status_file(self) -> None:
        target = status_path()
        temporary = target.with_name(f"status.{uuid.uuid4().hex}.tmp")
        payload = {
            "status": self.status,
            "scanning": bool(self.scan_in_progress),
            "paused": bool(self.paused),
            "current_mailbox": self.current_mailbox,
            "updated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "updated_at_unix": time.time(),
        }
        try:
            with temporary.open("w", encoding="utf-8") as stream:
                json.dump(payload, stream, ensure_ascii=False)
                stream.write("\n")
            os.replace(temporary, target)
        except OSError as exc:
            try:
                temporary.unlink()
            except OSError:
                pass
            self.logger.debug("status_write_failed error_type=%s", type(exc).__name__)

    def _poll_control_file(self) -> None:
        command = consume_control_command()
        if command is not None:
            self.logger.info(
                "control_command_received id=%s command=%s",
                command["id"], command["command"],
            )
            self.events.put(command["command"])

    def _process_events(self) -> None:
        self._poll_control_file()
        while True:
            try:
                event = self.events.get_nowait()
            except queue.Empty:
                break

            if isinstance(event, tuple):
                kind, payload = event
                if kind == "review_ready":
                    self._populate_review(payload)
                elif kind == "current_mailbox":
                    self.current_mailbox = str(payload or "")
                    self._write_status_file()
                elif kind == "review_error":
                    self.review_busy = False
                    if self.review_status is not None:
                        self.review_status.set(str(payload))
                elif kind == "clear_complete":
                    self._finish_clear(payload)
                continue

            if event == "settings":
                self._open_settings()
            elif event == "review":
                self._open_flag_review()
            elif event == "scan":
                self._start_scan()
            elif event == "toggle_pause":
                self.paused = not self.paused
                self._update_status(
                    "Scanning paused." if self.paused else "Scanning resumed."
                )
            elif event == "scan_complete":
                self.scan_in_progress = False
                self._write_status_file()
            elif event.startswith("status:"):
                self._update_status(event[len("status:"):])
            elif event == "quit":
                self._update_status("Stopped.")
                if self.icon is not None:
                    try:
                        self.icon.stop()
                    except Exception:
                        pass
                self.root.quit()
                self.root.destroy()
                return

        self.root.after(250, self._process_events)

    def _timer_scan(self) -> None:
        if not self.paused:
            self._start_scan()
        self.root.after(_scan_interval_ms(), self._timer_scan)

    def _start_scan(self) -> None:
        if self.paused:
            self._update_status("Scanning is paused.")
            return
        if self.scan_in_progress:
            self._update_status("A scan is already running.")
            return

        self.scan_in_progress = True
        self._update_status("Scanning the primary Inbox and Sent Itemsâ€¦")
        settings = {
            "lookback_days": self.settings["lookback_days"],
            "team_terms": list(self.settings["team_terms"]),
            "team_terms_require_comma": [],
            "recipient_addresses": list(self.settings["recipient_addresses"]),
            "signature_markers": list(self.settings["signature_markers"]),
        }
        worker = threading.Thread(
            target=self._scan_worker,
            args=(settings,),
            name="outlook-scan",
            daemon=True,
        )
        worker.start()

    def _scan_worker(self, settings: dict[str, Any]) -> None:
        try:
            counts = scan_open_conversations(settings)
            self.logger.info(
                "scan_complete messages=%d open=%d matching=%d flagged=%d already_flagged=%d tracking_errors=%d self_addressed=%d self_mailbox_unresolved=%d missing_conversation_id=%d skipped=%d flag_errors=%d folders=%d cached_mode=%d",
                counts["messages_scanned"],
                counts["open_threads"],
                counts["matching_threads"],
                counts["flagged"],
                counts["already_flagged"],
                counts["tracking_errors"],
                counts["self_addressed_threads"],
                counts["self_mailbox_unresolved"],
                counts["missing_conversation_id"],
                counts["skipped_items"],
                counts["flag_errors"],
                counts.get("folders_scanned", 0),
                counts.get("cached_mode", -1),
            )
            summary = (
                f"Scan complete {datetime.now():%Y-%m-%d %H:%M}: "
                f"{counts['messages_scanned']} messages, {counts['open_threads']} open/self-addressed candidates, "
                f"{counts['matching_threads']} matched, {counts['flagged']} flags applied, "
                f"{counts['reminders_cleared']} reminders cleared, "
                f"{counts['tracking_errors']} ownership-record errors, "
                f"{counts['already_flagged']} already flagged; "
                f"{counts['missing_conversation_id']} without ConversationID skipped, "
                f"{counts['flag_errors']} flag errors."
            )
            if counts.get("profile_status"):
                summary = "Scan skipped: " + counts["profile_status"]
            if counts["self_mailbox_unresolved"]:
                summary += " Current mailbox SMTP could not be resolved; self-addressed Sent Items were not considered."
            if counts.get("current_mailbox"):
                self.events.put(("current_mailbox", counts["current_mailbox"]))
            self._write_share_report(counts, status=summary)
            self.events.put("scan_complete")
            self.events.put("status:" + summary)
        except OutlookUnavailable:
            self.logger.info("scan_deferred reason=outlook_not_running")
            self._write_share_report(None, error="Classic Outlook is not open.")
            self.events.put("scan_complete")
            self.events.put(
                "status:Classic Outlook is not open. The next scan will retry automatically."
            )
        except Exception as exc:
            self.logger.error("scan_failed error_type=%s", type(exc).__name__)
            self._write_share_report(None, error=f"{type(exc).__name__}: {exc}"[:200])
            self.events.put("scan_complete")
            self.events.put(
                "status:Scan failed (" + type(exc).__name__ + "). The next scan will retry."
            )

    def _write_share_report(self, counts: dict[str, Any] | None, error: str = "", status: str = "") -> None:
        """Publish this PC's scan report to <DEA App>\\Logs\\.scanner (best effort)."""
        try:
            from diagnostics import write_report
            from settings_store import dea_scanner_profile

            path = write_report(dea_scanner_profile(), counts, error=error, status=status)
            self.logger.info("share_report %s", "written" if path else "skipped")
        except Exception as exc:
            self.logger.debug("share_report_failed error_type=%s", type(exc).__name__)

    def _open_settings(self) -> None:
        if self.settings_window is not None:
            try:
                if self.settings_window.winfo_exists():
                    self.settings_window.deiconify()
                    self.settings_window.lift()
                    self.settings_window.focus_force()
                    return
            except tk.TclError:
                pass

        window = tk.Toplevel(self.root)
        self.settings_window = window
        window.title("Outlook Team Scanner Settings")
        window.geometry("540x570")
        window.resizable(False, False)
        window.protocol("WM_DELETE_WINDOW", window.destroy)

        outer = tk.Frame(window, padx=16, pady=14)
        outer.pack(fill="both", expand=True)

        profile = dea_scanner_profile()
        if profile.get("available"):
            owner = profile.get("employee", "DEA user")
            keyword_text = ", ".join(profile.get("team_terms", [])) or "none configured"
            rules_text = f"DEA keywords for {owner}: {keyword_text}"
            lookback_text = f"Look back: {profile.get('lookback_days', 1)} day(s) (managed in DEA)"
            receiver_text = ", ".join(profile.get("recipient_addresses", [])) or "none configured"
        else:
            rules_text = profile.get("reason", "DEA keywords are unavailable.")
            lookback_text = "Lookback: unavailable until DEA is configured"
            receiver_text = "unavailable until DEA is configured"
        tk.Label(outer, text=lookback_text, anchor="w").grid(
            row=0, column=0, columnspan=2, sticky="ew"
        )
        tk.Label(
            outer,
            text=rules_text + "\nManage keywords in the Employees sheet of DEA_Config.xlsx.",
            wraplength=500,
            justify="left",
            anchor="w",
        ).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(12, 3))

        tk.Label(
            outer,
            text="Receiver SMTP address(es) (managed in DEA; one To recipient must match):",
            wraplength=500,
            justify="left",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(12, 2))
        tk.Label(outer, text=receiver_text, wraplength=500, justify="left", anchor="w").grid(
            row=3, column=0, columnspan=2, sticky="ew"
        )

        tk.Label(
            outer,
            text="Signature stop phrases (one per line; matching text below a phrase is ignored):",
            wraplength=500,
            justify="left",
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(12, 3))
        markers_box = tk.Text(outer, width=62, height=6, wrap="word")
        markers_box.grid(row=5, column=0, columnspan=2, sticky="ew")
        markers_box.insert("1.0", "\n".join(self.settings["signature_markers"]))

        startup_value = tk.BooleanVar(value=self.settings["start_with_windows"])
        tk.Checkbutton(
            outer,
            text="Start the companion when I sign in to Windows",
            variable=startup_value,
        ).grid(row=6, column=0, columnspan=2, sticky="w", pady=(10, 4))

        self.window_status = tk.StringVar(value=self.status)
        tk.Label(
            outer,
            textvariable=self.window_status,
            wraplength=500,
            justify="left",
            anchor="w",
        ).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(6, 8))

        config_path = str(settings_path())
        tk.Label(
            outer,
            text="Settings file: " + config_path,
            wraplength=500,
            justify="left",
            anchor="w",
        ).grid(row=8, column=0, columnspan=2, sticky="ew", pady=(0, 6))

        error_value = tk.StringVar(value="")
        tk.Label(
            outer,
            textvariable=error_value,
            fg="#9b1c1c",
            wraplength=500,
            justify="left",
            anchor="w",
        ).grid(row=9, column=0, columnspan=2, sticky="ew")

        buttons = tk.Frame(outer)
        buttons.grid(row=10, column=0, columnspan=2, sticky="e", pady=(10, 0))

        def save() -> None:
            try:
                markers = [
                    line.strip()
                    for line in markers_box.get("1.0", "end").splitlines()
                    if line.strip()
                ]
                updated = {
                    # Keep the legacy values intact as fallback for old DEA profiles.
                    "lookback_days": self.settings["lookback_days"],
                    "team_terms": [],
                    "recipient_addresses": list(self.settings["recipient_addresses"]),
                    "signature_markers": markers,
                    "start_with_windows": bool(startup_value.get()),
                }
                previous = self.settings
                save_settings(updated)
                try:
                    if updated["start_with_windows"] != previous["start_with_windows"]:
                        set_start_with_windows(updated["start_with_windows"])
                except Exception:
                    save_settings(previous)
                    raise
                self.settings = updated
                error_value.set("")
                self._update_status("Settings saved.")
                window.destroy()
            except Exception as exc:
                error_value.set("Settings could not be saved (" + type(exc).__name__ + ").")
                self.logger.error("settings_save_failed error_type=%s", type(exc).__name__)

        tk.Button(buttons, text="Save", width=12, command=save).pack(side="right", padx=(8, 0))
        tk.Button(buttons, text="Cancel", width=12, command=window.destroy).pack(side="right")
        tk.Button(
            buttons,
            text="Review flagged messages",
            command=self._open_flag_review,
        ).pack(side="left")

    def _open_flag_review(self) -> None:
        if self.review_window is not None:
            try:
                if self.review_window.winfo_exists():
                    self.review_window.deiconify()
                    self.review_window.lift()
                    self.review_window.focus_force()
                    return
            except tk.TclError:
                pass

        window = tk.Toplevel(self.root)
        self.review_window = window
        window.title("Review flagged messages")
        window.geometry("900x500")
        window.protocol("WM_DELETE_WINDOW", window.destroy)
        outer = tk.Frame(window, padx=12, pady=12)
        outer.pack(fill="both", expand=True)
        tk.Label(
            outer,
            text=(
                "Scanner-created flags are tracked. Possible legacy matches are unattributed; "
                "review each row before clearing it."
            ),
            wraplength=850,
            justify="left",
        ).pack(fill="x", pady=(0, 8))

        columns = ("source", "date", "subject")
        tree = ttk.Treeview(outer, columns=columns, show="headings", selectmode="extended")
        tree.heading("source", text="Source")
        tree.heading("date", text="Date")
        tree.heading("subject", text="Subject")
        tree.column("source", width=230, stretch=False)
        tree.column("date", width=150, stretch=False)
        tree.column("subject", width=480, stretch=True)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.review_tree = tree

        self.review_status = tk.StringVar(value="Loading flagged messages from Outlook…")
        tk.Label(outer, textvariable=self.review_status, anchor="w", justify="left").pack(
            fill="x", pady=(8, 6)
        )
        controls = tk.Frame(outer)
        controls.pack(fill="x")
        tk.Button(controls, text="Refresh", command=self._load_review_flags).pack(side="left")
        tk.Button(controls, text="Unflag selected…", command=self._unflag_selected).pack(side="right")
        self._load_review_flags()

    def _load_review_flags(self) -> None:
        if self.review_busy:
            if self.review_status is not None:
                self.review_status.set("A review or removal is already in progress.")
            return
        if self.scan_in_progress:
            if self.review_status is not None:
                self.review_status.set("Wait for the current scan to finish before reviewing flags.")
            return
        if self.review_status is not None:
            self.review_status.set("Loading tracked and possible legacy flags…")
        self.review_busy = True
        settings = {
            "lookback_days": self.settings["lookback_days"],
            "team_terms": list(self.settings["team_terms"]),
            "team_terms_require_comma": [],
            "recipient_addresses": list(self.settings["recipient_addresses"]),
            "signature_markers": list(self.settings["signature_markers"]),
        }
        tracked = load_tracked_flags()
        threading.Thread(
            target=self._review_worker,
            args=(settings, tracked),
            name="flag-review",
            daemon=True,
        ).start()

    def _review_worker(self, settings: dict[str, Any], tracked: list[dict[str, str]]) -> None:
        try:
            result = review_flag_candidates(settings, tracked)
            if result["stale_tracked"]:
                remove_tracked_flags(result["stale_tracked"])
            self.events.put(("review_ready", result))
        except OutlookUnavailable:
            self.events.put(("review_error", "Classic Outlook is not open."))
        except Exception as exc:
            self.logger.error("flag_review_failed error_type=%s", type(exc).__name__)
            self.events.put(("review_error", "Flag review failed (" + type(exc).__name__ + ")."))

    def _populate_review(self, result: dict[str, Any]) -> None:
        self.review_busy = False
        tree = self.review_tree
        if tree is None:
            return
        existing_rows = tree.get_children()
        if existing_rows:
            tree.delete(*existing_rows)
        self.review_rows.clear()
        row_number = 0
        for source_key, label in (
            ("tracked", "Scanner-created"),
            ("legacy", "Possible / unattributed (legacy)"),
        ):
            for row in result[source_key]:
                row_number += 1
                iid = f"flag-{row_number}"
                timestamp = row["date"]
                date_text = timestamp.strftime("%Y-%m-%d %H:%M") if timestamp else "Unknown date"
                tree.insert("", "end", iid=iid, values=(label, date_text, row["subject"]))
                self.review_rows[iid] = row
        summary = (
            f"{len(result['tracked'])} scanner-created flag(s); "
            f"{len(result['legacy'])} possible/unattributed legacy match(es) from the last 14 days; "
            f"{result['messages_scanned']} recent messages inspected."
        )
        if not result["mailbox_resolved"]:
            summary += " Current mailbox SMTP could not be resolved; self-addressed Sent Items were excluded."
        if self.review_status is not None:
            self.review_status.set(summary)

    def _unflag_selected(self) -> None:
        if self.review_tree is None:
            return
        selected = [self.review_rows[iid] for iid in self.review_tree.selection()]
        if not selected:
            messagebox.showinfo("Unflag selected", "Select one or more flagged messages first.")
            return
        tracked_count = sum(row["source"] == "tracked" for row in selected)
        legacy_count = len(selected) - tracked_count
        prompt = (
            f"Clear {len(selected)} selected follow-up flag(s)?\n\n"
            f"{tracked_count} scanner-created; {legacy_count} possible/unattributed legacy.\n"
            "This changes only the selected messages that are still flagged."
        )
        if not messagebox.askyesno("Confirm unflag", prompt, parent=self.review_window):
            return
        self.review_busy = True
        if self.review_status is not None:
            self.review_status.set("Clearing selected flags…")
        threading.Thread(
            target=self._clear_selected_worker,
            args=(selected,),
            name="clear-selected-flags",
            daemon=True,
        ).start()

    def _clear_selected_worker(self, selected: list[dict[str, Any]]) -> None:
        import pythoncom
        import win32com.client

        cleared = 0
        skipped = 0
        errors = 0
        tracked_keys = []
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            for row in selected:
                try:
                    item = namespace.GetItemFromID(row["entry_id"], row["store_id"])
                    if not bool(item.IsMarkedAsTask):
                        skipped += 1
                        continue
                    item.ClearTaskFlag()
                    item.Save()
                    cleared += 1
                    if row["source"] == "tracked":
                        tracked_keys.append((row["entry_id"], row["store_id"]))
                except Exception:
                    errors += 1
        except Exception:
            errors += len(selected)
        finally:
            pythoncom.CoUninitialize()

        if tracked_keys:
            try:
                remove_tracked_flags(tracked_keys)
            except Exception:
                errors += len(tracked_keys)
        self.events.put(("clear_complete", {"cleared": cleared, "skipped": skipped, "errors": errors}))

    def _finish_clear(self, result: dict[str, int]) -> None:
        self.review_busy = False
        summary = (
            f"Cleared {result['cleared']}; no longer flagged {result['skipped']}; "
            f"could not clear {result['errors']}. Refreshing list…"
        )
        if self.review_status is not None:
            self.review_status.set(summary)
        self._load_review_flags()


def main() -> None:
    hidden = "--hidden" in sys.argv[1:]
    OutlookTeamScanner().run(show_window=not hidden)


if __name__ == "__main__":
    main()
