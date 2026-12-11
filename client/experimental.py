"""One look for every experimental-feature warning (Outlook Scanner, Latest Details, Schedule Alerts)."""
import tkinter as tk

BG, FG = "#fff4d6", "#7a4b00"


def experimental_banner(parent, message, wraplength=560):
    """Boxed amber banner: '⚠ EXPERIMENTAL FEATURE — <message>'. Caller packs/grids it."""
    return tk.Label(parent, text="⚠ EXPERIMENTAL FEATURE — " + message,
                    wraplength=wraplength, justify="left", anchor="w",
                    bg=BG, fg=FG, bd=1, relief="solid", padx=10, pady=6, font=("Segoe UI", 9))
