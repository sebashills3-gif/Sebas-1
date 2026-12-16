"""Graphical interface of the securities bot.

Run it with:    python gui.py          (real mode: drives Chrome)
                python gui.py --demo   (simulated processes, no Chrome)

Design notes (they matter for packaging it later as a single .exe):

* Only the standard library is used for the interface (tkinter), so it
  bundles without extra dependencies and works without a console window
  (everything the processing code prints goes to the activity log).
* tkinter must be used from the main thread and Playwright from the thread
  that created it, so the processing runs in ONE worker thread and talks to
  the window through a queue. Questions that the processing code used to ask
  with input() arrive through interaction.py and become buttons in the
  window.
"""

import json
import locale
import os
import queue
import re
import subprocess
import sys
import threading
import traceback
import warnings
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import interaction

APP_TITLE = "Securities Bot"
SETTINGS_FILE = Path.home() / "SecuritiesBot_settings.json"

# ============================================================
# LOOK
# ============================================================

BG = "#F3F5F9"
CARD = "#FFFFFF"
BORDER = "#D9DEE7"
HEADER = "#12263F"
TEXT = "#1F2937"
MUTED = "#6B7280"
PRIMARY = "#0B5FFF"
PRIMARY_DARK = "#0846C2"
DANGER = "#C62828"
OK_FG, OK_BG = "#166534", "#DCFCE7"
WARN_FG, WARN_BG = "#92400E", "#FEF3C7"
ERR_FG, ERR_BG = "#B91C1C", "#FEE2E2"
ACTIVE_FG, ACTIVE_BG = "#1D4ED8", "#DBEAFE"
IDLE_FG, IDLE_BG = "#6B7280", "#E5E7EB"

if sys.platform.startswith("win"):
    FONT_FAMILY, MONO_FAMILY = "Segoe UI", "Consolas"
else:
    FONT_FAMILY, MONO_FAMILY = "DejaVu Sans", "DejaVu Sans Mono"

# ============================================================
# LANGUAGES
# ============================================================
# The English text is the key. Anything not listed is shown as is (for
# example the lines of the activity log, which come from the processing
# code and stay in English).

ES = {
    "Create securities in IMPACT, step by step":
        "Crea securities en IMPACT, paso a paso",
    "Chrome is closed": "Chrome está cerrado",
    "Opening Chrome...": "Abriendo Chrome...",
    "Chrome is open": "Chrome está abierto",
    "Open IMPACT": "Abrir IMPACT",
    "Click “Open IMPACT”, then log in and complete MFA in the Chrome window.":
        "Haz clic en “Abrir IMPACT”, inicia sesión y completa el MFA en la ventana de Chrome.",
    "Please wait while Chrome opens.":
        "Espera mientras se abre Chrome.",
    "Log in to IMPACT (and complete MFA) in Chrome, then choose what to run.":
        "Inicia sesión en IMPACT (y completa el MFA) en Chrome y elige qué ejecutar.",
    "What do you want to do?": "¿Qué quieres hacer?",
    "Full process": "Proceso completo",
    "TUR table, BLOOMBOT, Sanctions and IMPACT. You review and save each security yourself.":
        "Tabla del TUR, BLOOMBOT, Sanctions e IMPACT. Tú revisas y guardas cada security.",
    "Full process, auto-save": "Proceso completo, guardado automático",
    "Same as above, but IMPACT saves each security by itself.":
        "Igual que el anterior, pero IMPACT guarda cada security solo.",
    "Extraction only": "Solo extracción",
    "TUR screenshots and filtered Excel files. Stops before BLOOMBOT.":
        "Capturas del TUR y Excel filtrados. Se detiene antes de BLOOMBOT.",
    "From BLOOMBOT": "Desde BLOOMBOT",
    "Starts at BLOOMBOT with a filtered Excel that you choose.":
        "Empieza en BLOOMBOT con un Excel filtrado que eliges.",
    "Securities set up only": "Solo set up de securities",
    "Creates the securities in IMPACT from a GIMP XLS that you choose (assumes HBSI).":
        "Crea los securities en IMPACT a partir de un XLS GIMP que eliges (asume HBSI).",
    "Daily recap": "Recapitulación diaria",
    "Word document with today's screenshots, then BLOOMBOT and Sanctions for all of today's HBSI codes (you can add more).":
        "Documento de Word con las capturas de hoy, luego BLOOMBOT y Sanctions de todos los códigos HBSI de hoy (puedes agregar más).",
    "Add ISINs or CUSIPs manually (optional). They are added to the securities recorded today and run together with them. Separate them with spaces, commas or new lines.":
        "Agrega ISINs o CUSIPs a mano (opcional). Se suman a los securities registrados hoy y se corren juntos. Sepáralos con espacios, comas o saltos de línea.",
    "Start": "Iniciar",
    "Choose Excel...": "Elegir Excel...",
    "Extract": "Extracción",
    "PreStaging": "PreStaging",
    "Sanctions": "Sanctions",
    "PDF review": "Revisión PDF",
    "Ready": "Listo",
    "Working...": "Trabajando...",
    "Stopping...": "Deteniendo...",
    "Stopped.": "Detenido.",
    "Finished. Check the activity log and the Results tab.":
        "Terminó. Revisa el registro y la pestaña de resultados.",
    "Something went wrong. See the activity log.":
        "Algo salió mal. Revisa el registro.",
    "Chrome was closed. Open IMPACT again to continue.":
        "Se cerró Chrome. Abre IMPACT de nuevo para continuar.",
    "Stop": "Detener",
    "Needs your attention": "Necesita tu atención",
    "Activity log": "Registro",
    "Results": "Resultados",
    "Status": "Estado",
    "Security": "Security",
    "Detail": "Detalle",
    "Created (auto-saved)": "Creado (guardado automático)",
    "Saved (confirmed by you)": "Guardado (confirmado por ti)",
    "Prepared, not saved": "Preparado, sin guardar",
    "Error": "Error",
    "Not taken": "No tomado",
    "Open evidence folder": "Abrir carpeta de evidencia",
    "Exit": "Salir",
    "A process is running. Stop it and exit?":
        "Hay un proceso en curso. ¿Detenerlo y salir?",
    "Close Chrome as well?": "¿Cerrar también Chrome?",
    # questions that come from the processing code
    "Leave Chrome on the first page of the table. When it is ready, continue.":
        "Deja Chrome en la primera página de la tabla. Cuando esté listo, continúa.",
    "The table was not detected in Chrome. Go to the first page of the table and check again.":
        "No se detectó la tabla en Chrome. Ve a la primera página de la tabla y vuelve a comprobar.",
    "Save each security in IMPACT automatically?":
        "¿Guardar automáticamente cada security en IMPACT?",
    "Add ISINs or CUSIPs manually (optional). They are added to the securities extracted from the TUR and run together with them. Separate them with spaces, commas or new lines.":
        "Agrega ISINs o CUSIPs a mano (opcional). Se suman a los securities extraídos del TUR y se corren juntos. Sepáralos con espacios, comas o saltos de línea.",
    "Add and continue": "Agregar y continuar",
    "No manual codes": "Sin códigos manuales",
    "Continue": "Continuar",
    "Cancel": "Cancelar",
    "Check again": "Comprobar de nuevo",
    "Yes": "Sí",
    "No": "No",
    "I saved it": "Ya lo guardé",
    "I did not save it (skip)": "No lo guardé (omitir)",
    "Choose the filtered Excel (TUR_requests_filtered.xlsx)":
        "Elige el Excel filtrado (TUR_requests_filtered.xlsx)",
    "Choose the BLOOMBOT XLS (GIMP*.xls)":
        "Elige el XLS de BLOOMBOT (GIMP*.xls)",
}

# Questions with a variable part: (pattern, Spanish template).
ES_PATTERNS = [
    (
        re.compile(r"^Daily recap for (.*): (\d+) run\(s\) recorded, (\d+) HBSI code\(s\) from the day and (\d+) manual, (\d+) screenshot\(s\)\. Continue\?$", re.S),
        "Recapitulación diaria del {0}: {1} corrida(s) registradas, {2} código(s) HBSI del día y {3} manual(es), {4} captura(s). ¿Continuar?",
    ),
    (
        re.compile(r"^(.*) is ready on NSEX05\. Review it and save it by hand in IMPACT\.$", re.S),
        "{0} está listo en NSEX05. Revísalo y guárdalo a mano en IMPACT.",
    ),
]


def detect_language():
    """Saved choice, else the system language, else English."""
    try:
        saved = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        if saved.get("language") in ("en", "es"):
            return saved["language"]
    except Exception:
        pass
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            code = (locale.getdefaultlocale()[0] or "").lower()
        if code.startswith("es"):
            return "es"
    except Exception:
        pass
    return "en"


def save_language(language):
    try:
        SETTINGS_FILE.write_text(
            json.dumps({"language": language}), encoding="utf-8"
        )
    except Exception:
        pass


# ============================================================
# BRIDGE TO THE WORKER THREAD
# ============================================================

class QueueWriter:
    """Replaces sys.stdout/sys.stderr: sends every printed line to the
    window's activity log."""

    def __init__(self, events):
        self.events = events
        self._buffer = ""
        self._lock = threading.Lock()

    def write(self, text):
        if not text:
            return 0
        with self._lock:
            self._buffer += text.replace("\r\n", "\n").replace("\r", "\n")
            *lines, self._buffer = self._buffer.split("\n")
        for line in lines:
            self.events.put(("log", line))
        return len(text)

    def flush(self):
        with self._lock:
            rest, self._buffer = self._buffer, ""
        if rest:
            self.events.put(("log", rest))

    def isatty(self):
        return False


class GuiHandler:
    """interaction handler: runs in the worker thread, so it only puts
    events on the queue and waits for the window's answer."""

    def __init__(self, events):
        self.events = events

    def ask_choice(self, message, choices):
        answer = queue.Queue(1)
        self.events.put(("ask", message, choices, answer))
        return answer.get()

    def ask_text(self, message):
        answer = queue.Queue(1)
        self.events.put(("ask_text", message, answer))
        return answer.get()

    def choose_file(self, title_text, initial_folder):
        answer = queue.Queue(1)
        self.events.put(("choose_file", title_text, initial_folder, answer))
        return answer.get()

    def step(self, stage, text):
        self.events.put(("step", stage, text))

    def emit(self, event, payload):
        self.events.put((event, payload))


class Worker(threading.Thread):
    """The only thread that touches the backend (Playwright and the rest)."""

    def __init__(self, backend, events):
        super().__init__(daemon=True)
        self.backend = backend
        self.events = events
        self.tasks = queue.Queue()

    def run(self):
        while True:
            name, payload = self.tasks.get()
            try:
                if name == "open":
                    self._open()
                elif name == "run":
                    self._run(payload)
                elif name == "quit":
                    self._quit(payload)
                    return
            except BaseException:
                print("Unexpected error:\n" + traceback.format_exc())
                self.events.put(("task_end", "error"))

    def _open(self):
        interaction.clear_cancel()
        self.events.put(("browser", "opening"))
        try:
            self.backend.open()
            self.events.put(("browser", "open"))
        except Exception as error:
            print(f"Could not open Chrome: {error}")
            self.events.put(("browser", "closed"))

    def _run(self, option):
        interaction.clear_cancel()

        if not self.backend.is_open():
            print("Chrome is not open.")
            self.events.put(("browser", "closed"))
            self.events.put(("task_end", "no_browser"))
            return

        try:
            self.backend.run_option(option)
            status = "ok"
        except interaction.Cancelled:
            print("Stopped by you.")
            status = "cancelled"
        except Exception:
            print("Unexpected error:\n" + traceback.format_exc())
            status = "error"

        self.events.put(("task_end", status))

    def _quit(self, close_chrome):
        try:
            self.backend.close(close_chrome)
        except Exception as error:
            print(f"Could not close Chrome cleanly: {error}")


class PlaywrightBackend:
    """Real backend: drives Chrome through captura_sistema.py."""

    def __init__(self):
        self.playwright = None
        self.context = None
        self.page = None

    def open(self):
        from playwright.sync_api import sync_playwright
        import captura_sistema

        print("Opening Chrome and the system...", flush=True)
        if self.playwright is None:
            self.playwright = sync_playwright().start()
        self.context, self.page = captura_sistema.launch_browser(self.playwright)

    def is_open(self):
        try:
            return self.page is not None and not self.page.is_closed()
        except Exception:
            return False

    def run_option(self, option):
        import captura_sistema as cs

        page = self.page
        if option in (1, 2):
            cs.full_process_with_manual_codes(page, auto_save=(option == 2))
        elif option == 3:
            if cs.prepare_table(page):
                cs.extraction_only(page)
        elif option == 4:
            cs.from_bloombot(page)
        elif option == 5:
            cs.setup_only(page)
        elif option == 6:
            cs.daily_recap_process(page)

    def close(self, close_chrome):
        if close_chrome:
            if self.context is not None:
                self.context.close()
            if self.playwright is not None:
                self.playwright.stop()
        # Otherwise nothing is closed explicitly: Chrome is left as is.


# ============================================================
# WINDOW
# ============================================================

STAGE_ORDER = interaction.STAGES
STAGE_LABELS = {
    "extract": "Extract",
    "bloombot": "BLOOMBOT",
    "prestaging": "PreStaging",
    "sanctions": "Sanctions",
    "review": "PDF review",
    "impact": "IMPACT",
}

# (option number, title, description, button text)
CARDS = [
    (1, "Full process",
     "TUR table, BLOOMBOT, Sanctions and IMPACT. You review and save each "
     "security yourself.",
     "Start"),
    (2, "Full process, auto-save",
     "Same as above, but IMPACT saves each security by itself.",
     "Start"),
    (3, "Extraction only",
     "TUR screenshots and filtered Excel files. Stops before BLOOMBOT.",
     "Start"),
    (4, "From BLOOMBOT",
     "Starts at BLOOMBOT with a filtered Excel that you choose.",
     "Choose Excel..."),
    (5, "Securities set up only",
     "Creates the securities in IMPACT from a GIMP XLS that you choose "
     "(assumes HBSI).",
     "Choose Excel..."),
    (6, "Daily recap",
     "Word document with today's screenshots, then BLOOMBOT and Sanctions "
     "for all of today's HBSI codes (you can add more).",
     "Start"),
]

RESULT_COLORS = {
    "Created (auto-saved)": (OK_FG, OK_BG),
    "Saved (confirmed by you)": (OK_FG, OK_BG),
    "Prepared, not saved": (WARN_FG, WARN_BG),
    "Error": (ERR_FG, ERR_BG),
    "Not taken": (IDLE_FG, "#F3F4F6"),
}


class ScrollFrame(tk.Frame):
    """Vertical scrolling container; the scrollbar only appears when the
    content does not fit (small screens, high display scaling)."""

    def __init__(self, parent, bg):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0,
                                borderwidth=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical",
                                       command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._window = self.canvas.create_window((0, 0), window=self.inner,
                                                 anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner.bind("<Configure>", self._on_inner)
        self.canvas.bind("<Configure>", self._on_canvas)
        self.canvas.bind("<Enter>", self._bind_wheel)
        self.canvas.bind("<Leave>", self._unbind_wheel)

    def _on_inner(self, _event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"),
                              width=self.inner.winfo_reqwidth())
        self._update_scrollbar()

    def _on_canvas(self, event):
        self.canvas.itemconfigure(self._window, width=event.width)
        self._update_scrollbar()

    def _update_scrollbar(self):
        if self.inner.winfo_reqheight() > self.canvas.winfo_height() > 1:
            self.scrollbar.pack(side="right", fill="y")
        else:
            self.scrollbar.pack_forget()
            self.canvas.yview_moveto(0)

    def _bind_wheel(self, _event):
        self.canvas.bind_all("<MouseWheel>", self._on_wheel)
        self.canvas.bind_all("<Button-4>", self._on_wheel)
        self.canvas.bind_all("<Button-5>", self._on_wheel)

    def _unbind_wheel(self, _event):
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.unbind_all(sequence)

    def _on_wheel(self, event):
        if not self.scrollbar.winfo_ismapped():
            return
        if event.num == 4:
            step = -1
        elif event.num == 5:
            step = 1
        else:
            step = -1 if event.delta > 0 else 1
        self.canvas.yview_scroll(step, "units")


class App:
    def __init__(self, root, backend):
        self.root = root
        self.backend = backend
        self.events = queue.Queue()
        self.language = detect_language()

        self.busy = False
        self.browser_state = "closed"        # closed | opening | open
        self.evidence_folder = None
        self.pending_answer = None           # queue waiting for a prompt
        self.exit_after_task = False
        self.status_key = "Ready"            # key of the status text
        self.step_text = ""
        self.stage_state = {}
        self.translatables = []              # (widget, option, english)

        interaction.set_handler(GuiHandler(self.events))
        sys.stdout = QueueWriter(self.events)
        sys.stderr = sys.stdout

        self.worker = Worker(backend, self.events)
        self.worker.start()

        self._poll_id = None
        self._build()
        self._reset_stages()
        self._apply_language()
        self._render_connection()
        self._render_busy()
        self._poll_id = self.root.after(100, self._poll)

    # ---------------- translation ----------------

    def tr(self, text):
        if self.language == "es":
            return ES.get(text, text)
        return text

    def tr_prompt(self, message):
        if self.language == "es":
            if message in ES:
                return ES[message]
            for pattern, template in ES_PATTERNS:
                matched = pattern.match(message)
                if matched:
                    return template.format(*matched.groups())
        return message

    def _t(self, widget, english, option="text"):
        """Register a widget text so it follows the selected language."""
        self.translatables.append((widget, option, english))
        widget.configure(**{option: self.tr(english)})
        return widget

    def _apply_language(self):
        for widget, option, english in self.translatables:
            widget.configure(**{option: self.tr(english)})
        for stage, label in self.stage_labels.items():
            label.configure(text=self.tr(STAGE_LABELS[stage]))
        self.notebook.tab(0, text=self.tr("Activity log"))
        self.notebook.tab(1, text=self.tr("Results"))
        for column, english in (("status", "Status"), ("security", "Security"), ("detail", "Detail")):
            self.tree.heading(column, text=self.tr(english))
        for button, language in ((self.btn_en, "en"), (self.btn_es, "es")):
            button.configure(
                style="LangOn.TButton" if language == self.language else "Lang.TButton"
            )
        self._render_connection()
        self._render_status()
        self._relabel_results()

    def _set_language(self, language):
        self.language = language
        save_language(language)
        self._apply_language()

    # ---------------- construction ----------------

    def _build(self):
        root = self.root
        root.title(APP_TITLE)
        root.configure(bg=BG)
        screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
        width = min(1180, screen_w - 40)
        height = min(740, screen_h - 70)
        root.minsize(min(980, width), min(620, height))
        x = max((screen_w - width) // 2, 0)
        y = max((screen_h - height) // 3, 0)
        root.geometry(f"{width}x{height}+{x}+{y}")
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        self._styles()

        # ---- header
        header = tk.Frame(root, bg=HEADER)
        header.pack(fill="x")
        title_box = tk.Frame(header, bg=HEADER)
        title_box.pack(side="left", padx=24, pady=9)
        tk.Label(title_box, text=APP_TITLE, bg=HEADER, fg="white",
                 font=(FONT_FAMILY, 19, "bold")).pack(anchor="w")
        self._t(tk.Label(title_box, bg=HEADER, fg="#B6C4D8",
                         font=(FONT_FAMILY, 10)),
                "Create securities in IMPACT, step by step").pack(anchor="w")

        lang_box = tk.Frame(header, bg=HEADER)
        lang_box.pack(side="right", padx=24)
        self.btn_en = ttk.Button(lang_box, text="EN", width=4,
                                 command=lambda: self._set_language("en"))
        self.btn_es = ttk.Button(lang_box, text="ES", width=4,
                                 command=lambda: self._set_language("es"))
        self.btn_en.pack(side="left", padx=(0, 4))
        self.btn_es.pack(side="left")

        # ---- footer (packed before the body so it never gets cut off)
        footer = tk.Frame(root, bg=BG)
        footer.pack(side="bottom", fill="x", padx=24, pady=(0, 14))
        self.btn_folder = ttk.Button(footer, style="Secondary.TButton",
                                     command=self._open_evidence_folder)
        self._t(self.btn_folder, "Open evidence folder")
        self.btn_folder.pack(side="left")
        btn_exit = ttk.Button(footer, style="Secondary.TButton",
                              command=self._on_close)
        self._t(btn_exit, "Exit")
        btn_exit.pack(side="right")
        self.btn_folder.state(["disabled"])

        body = tk.Frame(root, bg=BG)
        body.pack(fill="both", expand=True, padx=24, pady=(14, 10))
        body.columnconfigure(0, weight=0)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(1, weight=1)

        # ---- connection card (full width)
        conn = self._card(body)
        conn.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        inner = tk.Frame(conn, bg=CARD)
        inner.pack(fill="x", padx=16, pady=8)
        self.dot = tk.Canvas(inner, width=18, height=18, bg=CARD,
                             highlightthickness=0)
        self.dot.pack(side="left", padx=(0, 12))
        text_box = tk.Frame(inner, bg=CARD)
        text_box.pack(side="left", fill="x", expand=True)
        self.conn_title = tk.Label(text_box, bg=CARD, fg=TEXT, anchor="w",
                                   font=(FONT_FAMILY, 12, "bold"))
        self.conn_title.pack(fill="x")
        self.conn_hint = tk.Label(text_box, bg=CARD, fg=MUTED, anchor="w",
                                  justify="left", wraplength=700,
                                  font=(FONT_FAMILY, 10))
        self.conn_hint.pack(fill="x")
        self.btn_open = ttk.Button(inner, style="Primary.TButton",
                                   command=self._on_open_browser)
        self._t(self.btn_open, "Open IMPACT")
        self.btn_open.pack(side="right")

        # ---- left column: what to run
        left_scroll = ScrollFrame(body, BG)
        left_scroll.grid(row=1, column=0, sticky="ns", padx=(0, 14))
        left = left_scroll.inner
        self._t(tk.Label(left, bg=BG, fg=TEXT, anchor="w",
                         font=(FONT_FAMILY, 12, "bold")),
                "What do you want to do?").pack(fill="x", pady=(0, 6))
        self.action_buttons = []
        for option, title, description, button_text in CARDS:
            self._action_card(left, option, title, description, button_text)

        # ---- right column: progress, questions, log
        right = tk.Frame(body, bg=BG)
        right.grid(row=1, column=1, sticky="nsew")

        progress = self._card(right)
        progress.pack(fill="x", pady=(0, 10))
        chips = tk.Frame(progress, bg=CARD)
        chips.pack(fill="x", padx=14, pady=(12, 6))
        self.stage_labels = {}
        for column, stage in enumerate(STAGE_ORDER):
            chips.columnconfigure(column, weight=1, uniform="chips")
            label = tk.Label(chips, pady=4, font=(FONT_FAMILY, 9, "bold"))
            label.grid(row=0, column=column, sticky="ew",
                       padx=(0 if column == 0 else 3, 0))
            self.stage_labels[stage] = label
            self.stage_state[stage] = "idle"
        status_row = tk.Frame(progress, bg=CARD)
        status_row.pack(fill="x", padx=14, pady=(0, 10))
        self.status_label = tk.Label(status_row, bg=CARD, fg=TEXT, anchor="w",
                                     justify="left", wraplength=470,
                                     font=(FONT_FAMILY, 11))
        self.status_label.pack(side="left", fill="x", expand=True)
        status_row.bind(
            "<Configure>",
            lambda e: self.status_label.configure(wraplength=max(e.width - 150, 200)),
        )
        self.btn_stop = ttk.Button(status_row, style="Danger.TButton",
                                   command=self._on_stop)
        self._t(self.btn_stop, "Stop")
        self.progressbar = ttk.Progressbar(progress, mode="indeterminate")

        # prompt bar (hidden until the processing needs an answer)
        self.prompt_frame = tk.Frame(right, bg=WARN_BG,
                                     highlightbackground="#F5C46B",
                                     highlightthickness=2)
        self._t(tk.Label(self.prompt_frame, bg=WARN_BG, fg=WARN_FG, anchor="w",
                         font=(FONT_FAMILY, 10, "bold")),
                "Needs your attention").pack(fill="x", padx=14, pady=(8, 0))
        self.prompt_message = tk.Label(self.prompt_frame, bg=WARN_BG, fg=TEXT,
                                       anchor="w", justify="left",
                                       wraplength=560,
                                       font=(FONT_FAMILY, 12))
        self.prompt_message.pack(fill="x", padx=14, pady=(2, 8))
        self.prompt_text_box = tk.Text(
            self.prompt_frame, height=4, wrap="word", relief="solid",
            borderwidth=1, font=(MONO_FAMILY, 10), bg="white", fg=TEXT,
        )
        self.prompt_buttons = tk.Frame(self.prompt_frame, bg=WARN_BG)
        self.prompt_buttons.pack(fill="x", padx=14, pady=(0, 10))
        self.prompt_frame.bind(
            "<Configure>",
            lambda e: self.prompt_message.configure(wraplength=max(e.width - 40, 200)),
        )

        # notebook: log and results
        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill="both", expand=True)

        log_tab = tk.Frame(self.notebook, bg=CARD)
        self.notebook.add(log_tab, text="Activity log")
        self.log = tk.Text(log_tab, wrap="word", state="disabled",
                           font=(MONO_FAMILY, 10), bg="#0F172A", fg="#E2E8F0",
                           relief="flat", padx=10, pady=8, height=6)
        scroll = ttk.Scrollbar(log_tab, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        for tag, color in (("error", "#FCA5A5"), ("warn", "#FCD34D"),
                           ("ok", "#86EFAC"), ("dim", "#64748B"),
                           ("stamp", "#64748B")):
            self.log.tag_configure(tag, foreground=color)

        results_tab = tk.Frame(self.notebook, bg=CARD)
        self.notebook.add(results_tab, text="Results")
        self.tree = ttk.Treeview(results_tab,
                                 columns=("status", "security", "detail"),
                                 show="headings", selectmode="browse")
        self.tree.column("status", width=235, minwidth=150, stretch=False,
                         anchor="w")
        self.tree.column("security", width=140, minwidth=110, stretch=False,
                         anchor="w")
        self.tree.column("detail", width=300, minwidth=200, stretch=True,
                         anchor="w")
        tree_scroll = ttk.Scrollbar(results_tab, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        tree_scroll.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        for status, (fg, bg) in RESULT_COLORS.items():
            self.tree.tag_configure(status, foreground=fg, background=bg)
        self.result_rows = []                # (status, label, detail)
        self.tree.bind("<Double-1>", self._show_result_detail)

    def _styles(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        base = (FONT_FAMILY, 11)
        bold = (FONT_FAMILY, 11, "bold")
        style.configure(".", font=base, background=BG)
        for name, bg, active, fg in (
            ("Primary", PRIMARY, PRIMARY_DARK, "white"),
            ("Danger", DANGER, "#9B1C1C", "white"),
            ("Secondary", "#E5E7EB", "#D1D5DB", TEXT),
        ):
            style.configure(f"{name}.TButton", font=bold, foreground=fg,
                            background=bg, padding=(16, 9), borderwidth=0,
                            focusthickness=2, focuscolor="#93C5FD")
            style.map(f"{name}.TButton",
                      background=[("disabled", "#E5E7EB"), ("active", active)],
                      foreground=[("disabled", "#9CA3AF")])
        style.configure("Lang.TButton", font=(FONT_FAMILY, 10, "bold"),
                        background="#2B4468", foreground="#DCE6F5",
                        padding=(6, 4), borderwidth=0)
        style.map("Lang.TButton", background=[("active", "#3A5782")])
        style.configure("LangOn.TButton", font=(FONT_FAMILY, 10, "bold"),
                        background="white", foreground=HEADER,
                        padding=(6, 4), borderwidth=0)
        style.map("LangOn.TButton", background=[("active", "#F3F4F6")])
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(16, 7), font=base,
                        background="#E5E7EB", foreground=MUTED)
        style.map("TNotebook.Tab",
                  background=[("selected", CARD)],
                  foreground=[("selected", TEXT)])
        style.configure("Treeview", rowheight=28, font=base, borderwidth=0)
        style.configure("Treeview.Heading", font=bold, padding=6)
        style.configure("Horizontal.TProgressbar", background=PRIMARY,
                        troughcolor="#E5E7EB", borderwidth=0, thickness=8)

    def _card(self, parent):
        return tk.Frame(parent, bg=CARD, highlightbackground=BORDER,
                        highlightthickness=1)

    def _action_card(self, parent, option, title, description, button_text):
        card = self._card(parent)
        card.pack(fill="x", pady=(0, 7))
        card.columnconfigure(1, weight=1)
        tk.Label(card, text=str(option), bg=PRIMARY, fg="white", width=2,
                 font=(FONT_FAMILY, 11, "bold")).grid(
            row=0, column=0, rowspan=2, sticky="n", padx=(12, 10), pady=12)
        self._t(tk.Label(card, bg=CARD, fg=TEXT, anchor="w", justify="left",
                         wraplength=210, font=(FONT_FAMILY, 11, "bold")),
                title).grid(row=0, column=1, sticky="w", pady=(8, 0))
        button = ttk.Button(card, style="Primary.TButton", width=13,
                            command=lambda: self._on_action(option))
        self._t(button, button_text)
        button.grid(row=0, column=2, padx=12, pady=(6, 0), sticky="e")
        self._t(tk.Label(card, bg=CARD, fg=MUTED, anchor="nw", justify="left",
                         wraplength=330, font=(FONT_FAMILY, 9)),
                description).grid(row=1, column=1, columnspan=2, sticky="w",
                                  padx=(0, 12), pady=(0, 8))
        self.action_buttons.append(button)

    # ---------------- rendering ----------------

    def _render_connection(self):
        state = self.browser_state
        color, title, hint = {
            "closed": ("#9CA3AF", "Chrome is closed",
                       "Click “Open IMPACT”, then log in and complete MFA in the Chrome window."),
            "opening": ("#F59E0B", "Opening Chrome...",
                        "Please wait while Chrome opens."),
            "open": ("#16A34A", "Chrome is open",
                     "Log in to IMPACT (and complete MFA) in Chrome, then choose what to run."),
        }[state]
        self.dot.delete("all")
        self.dot.create_oval(2, 2, 16, 16, fill=color, outline="")
        self.conn_title.configure(text=self.tr(title))
        self.conn_hint.configure(text=self.tr(hint))

    def _render_status(self):
        text = self.tr(self.status_key)
        if self.busy and self.step_text:
            text = self.step_text
        self.status_label.configure(text=text)

    def _render_busy(self):
        """Enable or disable the controls according to what is running."""
        can_start = (self.browser_state == "open") and not self.busy
        for button in self.action_buttons:
            button.state(["!disabled"] if can_start else ["disabled"])
        self.btn_open.state(
            ["!disabled"] if (self.browser_state == "closed" and not self.busy)
            else ["disabled"]
        )
        if self.busy:
            self.btn_stop.pack(side="right", padx=(12, 0))
            self.progressbar.pack(fill="x", padx=14, pady=(0, 12))
            self.progressbar.start(14)
        else:
            self.btn_stop.pack_forget()
            self.progressbar.stop()
            self.progressbar.pack_forget()
        self._render_status()

    def _set_stage(self, stage, state):
        self.stage_state[stage] = state
        palette = {
            "idle": (IDLE_FG, IDLE_BG, ""),
            "active": (ACTIVE_FG, ACTIVE_BG, "● "),
            "done": (OK_FG, OK_BG, "✓ "),
            "error": (ERR_FG, ERR_BG, "✗ "),
            "stopped": (WARN_FG, WARN_BG, "■ "),
        }
        fg, bg, mark = palette[state]
        label = self.stage_labels[stage]
        label.configure(fg=fg, bg=bg,
                        text=mark + self.tr(STAGE_LABELS[stage]))

    def _reset_stages(self):
        for stage in STAGE_ORDER:
            self._set_stage(stage, "idle")

    # ---------------- user actions ----------------

    def _on_open_browser(self):
        if self.browser_state != "closed" or self.busy:
            return
        self.browser_state = "opening"
        self._render_connection()
        self._render_busy()
        self.worker.tasks.put(("open", None))

    def _on_action(self, option):
        if self.busy or self.browser_state != "open":
            return
        self.busy = True
        self.step_text = self.tr("Working...")
        self.status_key = "Working..."
        self._reset_stages()
        self._render_busy()
        self.worker.tasks.put(("run", option))

    def _on_stop(self):
        if not self.busy:
            return
        interaction.request_cancel()
        self.btn_stop.state(["disabled"])
        self.step_text = ""
        self.status_key = "Stopping..."
        self._render_status()
        if self.pending_answer is not None:
            self._hide_prompt()
            self.pending_answer.put(None)
            self.pending_answer = None

    def _open_evidence_folder(self):
        if not self.evidence_folder:
            return
        folder = str(self.evidence_folder)
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)                      # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
        except Exception as error:
            messagebox.showerror(APP_TITLE, str(error))

    def _on_close(self):
        if self.busy:
            if not messagebox.askyesno(
                APP_TITLE, self.tr("A process is running. Stop it and exit?"),
                parent=self.root,
            ):
                return
            self.exit_after_task = True
            self._on_stop()
            return
        self._exit_flow()

    def _exit_flow(self):
        close_chrome = False
        if self.browser_state == "open":
            answer = messagebox.askyesnocancel(
                APP_TITLE, self.tr("Close Chrome as well?"), parent=self.root
            )
            if answer is None:
                self.exit_after_task = False
                return
            close_chrome = answer
        self.worker.tasks.put(("quit", close_chrome))
        self._wait_worker(0)

    def _wait_worker(self, waited_ms):
        if self.worker.is_alive() and waited_ms < 20000:
            self.root.after(200, lambda: self._wait_worker(waited_ms + 200))
        else:
            if self._poll_id is not None:
                self.root.after_cancel(self._poll_id)
            self.root.destroy()

    # ---------------- prompts ----------------

    def _show_prompt(self, message, choices, answer):
        self.prompt_text_box.pack_forget()
        self.pending_answer = answer
        self.prompt_message.configure(text=self.tr_prompt(message))
        for child in self.prompt_buttons.winfo_children():
            child.destroy()
        for position, (key, label, _) in enumerate(choices):
            style = "Primary.TButton" if position == 0 else "Secondary.TButton"
            button = ttk.Button(
                self.prompt_buttons, style=style, text=self.tr_prompt(label),
                command=lambda k=key: self._answer_prompt(k),
            )
            button.pack(side="left", padx=(0, 10))
            if position == 0:
                button.focus_set()
        self.prompt_frame.pack(fill="x", pady=(0, 10), before=self.notebook)
        self._attract_attention()

    def _show_text_prompt(self, message, answer):
        """Prompt with a text box (used to type manual ISINs / CUSIPs)."""
        self.pending_answer = answer
        self.prompt_message.configure(text=self.tr_prompt(message))
        self.prompt_text_box.delete("1.0", "end")
        self.prompt_text_box.pack(fill="x", padx=14, pady=(0, 8),
                                  before=self.prompt_buttons)
        for child in self.prompt_buttons.winfo_children():
            child.destroy()
        for position, (label, add) in enumerate((
            ("Add and continue", True), ("No manual codes", False),
        )):
            button = ttk.Button(
                self.prompt_buttons,
                style="Primary.TButton" if position == 0 else "Secondary.TButton",
                text=self.tr(label),
                command=lambda a=add: self._answer_text(a),
            )
            button.pack(side="left", padx=(0, 10))
        self.prompt_frame.pack(fill="x", pady=(0, 10), before=self.notebook)
        self.prompt_text_box.focus_set()
        self._attract_attention()

    def _answer_text(self, add):
        text = self.prompt_text_box.get("1.0", "end").strip() if add else ""
        answer, self.pending_answer = self.pending_answer, None
        self._hide_prompt()
        if answer is not None:
            answer.put(text)

    def _hide_prompt(self):
        self.prompt_text_box.pack_forget()
        self.prompt_frame.pack_forget()

    def _answer_prompt(self, key):
        answer, self.pending_answer = self.pending_answer, None
        self._hide_prompt()
        if answer is not None:
            answer.put(key)

    def _attract_attention(self):
        try:
            self.root.bell()
            self.root.deiconify()
            self.root.lift()
            self.root.attributes("-topmost", True)
            self.root.after(400, lambda: self.root.attributes("-topmost", False))
        except Exception:
            pass

    def _choose_file(self, title_text, initial_folder, answer):
        path = filedialog.askopenfilename(
            parent=self.root,
            title=self.tr_prompt(title_text),
            initialdir=str(initial_folder),
            filetypes=[("Excel", "*.xlsx *.xls"), ("*", "*.*")],
        )
        answer.put(Path(path) if path else None)

    # ---------------- log and results ----------------

    def _log_line(self, line):
        lowered = line.lower()
        if "!!" in line or "error" in lowered or "could not" in lowered \
                or "not been" in lowered or "failed" in lowered:
            tag = "error"
        elif "warning" in lowered or "no result" in lowered:
            tag = "warn"
        elif set(line.strip()) <= set("=-") and line.strip():
            tag = "dim"
        elif any(word in lowered for word in
                 ("saved", "created", "finished", "clicked", "moved",
                  "pasted", "all ") ):
            tag = "ok"
        else:
            tag = None
        self.log.configure(state="normal")
        self.log.insert("end", datetime.now().strftime("%H:%M:%S  "), "stamp")
        self.log.insert("end", line + "\n", tag or ())
        self.log.see("end")
        self.log.configure(state="disabled")

    def _fill_results(self, results):
        self.result_rows = list(results)
        self._relabel_results()
        self.notebook.select(1)

    def _show_result_detail(self, _event):
        selected = self.tree.selection()
        if not selected:
            return
        status, label, detail = self.tree.item(selected[0], "values")
        messagebox.showinfo(APP_TITLE, f"{label}\n{status}\n\n{detail}",
                            parent=self.root)

    def _relabel_results(self):
        self.tree.delete(*self.tree.get_children())
        for status, label, detail in self.result_rows:
            self.tree.insert("", "end", values=(self.tr(status), label, detail),
                             tags=(status,))

    # ---------------- events from the worker ----------------

    def _on_step(self, stage, text):
        if stage not in STAGE_ORDER:
            return
        position = STAGE_ORDER.index(stage)
        for earlier in STAGE_ORDER[:position]:
            if self.stage_state[earlier] == "active":
                self._set_stage(earlier, "done")
        if self.stage_state[stage] != "active":
            self._set_stage(stage, "active")
        self.step_text = text
        self._render_status()

    def _on_task_end(self, status):
        self.busy = False
        self.step_text = ""
        active = [s for s in STAGE_ORDER if self.stage_state[s] == "active"]
        for stage in active:
            self._set_stage(
                stage,
                {"ok": "done", "cancelled": "stopped"}.get(status, "error"),
            )
        self.status_key = {
            "ok": "Finished. Check the activity log and the Results tab.",
            "cancelled": "Stopped.",
            "no_browser": "Chrome was closed. Open IMPACT again to continue.",
        }.get(status, "Something went wrong. See the activity log.")
        self.btn_stop.state(["!disabled"])
        self._hide_prompt()
        self.pending_answer = None
        self._render_busy()
        if self.exit_after_task:
            self.exit_after_task = False
            self._exit_flow()

    def _poll(self):
        try:
            for _ in range(200):
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "log":
                    self._log_line(event[1])
                elif kind == "ask":
                    self._show_prompt(event[1], event[2], event[3])
                elif kind == "ask_text":
                    self._show_text_prompt(event[1], event[2])
                elif kind == "choose_file":
                    self._choose_file(event[1], event[2], event[3])
                elif kind == "step":
                    self._on_step(event[1], event[2])
                elif kind == "evidence_folder":
                    self.evidence_folder = event[1]
                    self.btn_folder.state(["!disabled"])
                elif kind == "impact_results":
                    self._fill_results(event[1])
                elif kind == "browser":
                    self.browser_state = event[1]
                    self._render_connection()
                    self._render_busy()
                elif kind == "task_end":
                    self._on_task_end(event[1])
        except queue.Empty:
            pass
        self._poll_id = self.root.after(100, self._poll)


def enable_high_dpi():
    """Sharp text on Windows high-resolution screens."""
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def main():
    if "--demo" in sys.argv:
        from gui_demo import DemoBackend
        backend = DemoBackend()
    else:
        backend = PlaywrightBackend()

    enable_high_dpi()
    root = tk.Tk()
    App(root, backend)
    root.mainloop()


if __name__ == "__main__":
    main()
