"""Bridge between the processing code and whatever interface drives it.

The processing modules never call input() or open dialogs themselves: they
ask this module. By default the questions are asked on the console, so
`python captura_sistema.py` keeps working as before. The graphical interface
(gui.py) installs its own handler with set_handler() so the same questions
become buttons and dialogs, and the progress information is shown on screen.

Everything here is thread-safe on purpose: the graphical interface runs the
processing in a worker thread.
"""

import threading
from pathlib import Path


class Cancelled(BaseException):
    """The user pressed Stop.

    It derives from BaseException (like KeyboardInterrupt) so the many
    `except Exception` blocks of the processing code do not swallow it.
    """


# Pipeline stages, in order, used by the progress display.
STAGES = ("extract", "bloombot", "prestaging", "sanctions", "review", "impact")


class ConsoleHandler:
    """Default handler: questions on the console, no progress display."""

    def ask_choice(self, message, choices):
        """choices: list of (key, label, console_key); console_key is what
        the user types ('' = just Enter). Returns the chosen key."""
        print()
        print(message)
        options = " | ".join(
            f"{console_key or 'Enter'} = {label}"
            for _, label, console_key in choices
        )
        while True:
            answer = input(f"{options}: ").strip().lower()
            for key, _, console_key in choices:
                if answer == console_key.lower():
                    return key
            print("Invalid answer.")

    def ask_text(self, message):
        """Free text (may span several lines in the window). On the console
        it is a single line; Enter alone means no text."""
        print()
        print(message)
        return input("> ").strip()

    def choose_file(self, title_text, initial_folder):
        """Windows file picker; asks for the path on the console if it is
        not available. Returns a Path, or None if cancelled."""
        file_types = [("Excel", "*.xlsx *.xls"), ("All files", "*.*")]

        try:
            import tkinter as tk
            from tkinter import filedialog

            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            file_path = filedialog.askopenfilename(
                title=title_text,
                initialdir=str(initial_folder),
                filetypes=file_types,
                parent=root,
            )
            root.destroy()

        except Exception:
            file_path = input(
                f"{title_text}\nType the file path: "
            ).strip().strip('"')

        return Path(file_path) if file_path else None

    def step(self, stage, text):
        pass

    def emit(self, event, payload):
        pass


_handler = ConsoleHandler()
_cancel = threading.Event()


def set_handler(handler):
    global _handler
    _handler = handler


# ---------------- questions ----------------

def ask_choice(message, choices):
    """Ask the user to pick one of `choices` ((key, label, console_key)
    tuples) and return the chosen key."""
    check_cancel()
    answer = _handler.ask_choice(message, choices)
    check_cancel()
    return answer


def confirm(message, default=False):
    """Yes/No question. Returns True for yes."""
    yes_first = [("yes", "Yes", "y"), ("no", "No", "n")]
    if default:
        choices = yes_first
    else:
        choices = list(reversed(yes_first))
    return ask_choice(message, choices) == "yes"


def ask_text(message):
    """Ask for free text. Returns the text ('' if the user typed nothing)."""
    check_cancel()
    text = _handler.ask_text(message)
    check_cancel()
    return (text or "").strip()


def choose_file(title_text, initial_folder):
    """Let the user pick a file. Returns a Path, or None if cancelled."""
    check_cancel()
    file_path = _handler.choose_file(title_text, initial_folder)
    check_cancel()
    return file_path


# ---------------- progress ----------------

def step(stage, text):
    """Announce that the pipeline reached `stage` (one of STAGES)."""
    _handler.step(stage, text)


def emit(event, payload=None):
    """Publish data for the interface: "evidence_folder" (Path) and
    "impact_results" (list of (status, label, detail))."""
    _handler.emit(event, payload)


# ---------------- cancellation ----------------

def request_cancel():
    _cancel.set()


def clear_cancel():
    _cancel.clear()


def check_cancel():
    """Raise Cancelled if the user pressed Stop. Called in the long loops."""
    if _cancel.is_set():
        raise Cancelled()
