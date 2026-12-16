"""Daily recap support.

Every run that sends codes to BLOOMBOT, and every extraction that takes
screenshots, is recorded in a small log file for the day (Daily Recap/
daily_log_YYYY-MM-DD.json). The daily recap then:

* gathers the HBSI codes of the day (without repeats),
* puts all the screenshots of the day's evidence folders into one Word
  document, and
* lets the caller run all the codes together through BLOOMBOT and the
  Sanctions Check.

The Word document needs: pip install python-docx
"""

import json
import os
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

DAILY_FOLDER = Path.cwd() / "Daily Recap"

# Largest size of a screenshot in the Word document, in inches (the page has
# 0.7 inch margins).
MAX_PICTURE_WIDTH_IN = 7.0
MAX_PICTURE_HEIGHT_IN = 8.6


# ============================================================
# DAILY LOG
# ============================================================

def _log_path(day):
    return DAILY_FOLDER / f"daily_log_{day:%Y-%m-%d}.json"


def _load(day):
    try:
        return json.loads(_log_path(day).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"date": f"{day:%Y-%m-%d}", "runs": []}


def record_run(kind, folder, codes=(), when=None):
    """Record a run in today's log.

    `kind` is "extraction" (screenshots taken) or "bloombot" (codes sent to
    BLOOMBOT); `folder` is the evidence folder; `codes` are the raw HBSI
    codes of the run. A problem writing the log never interrupts the run.
    """
    when = when or datetime.now()
    try:
        data = _load(when.date())
        data["runs"].append({
            "time": when.strftime("%H:%M:%S"),
            "kind": kind,
            "folder": str(Path(folder).resolve()),
            "codes": list(codes),
        })
        DAILY_FOLDER.mkdir(parents=True, exist_ok=True)
        path = _log_path(when.date())
        temporary = path.with_suffix(".tmp")
        temporary.write_text(json.dumps(data, indent=2), encoding="utf-8")
        os.replace(temporary, path)
    except Exception as error:
        print(f"Warning: could not update the daily log: {error}")


@dataclass
class DaySummary:
    day: date
    runs: list = field(default_factory=list)       # every logged run
    codes: list = field(default_factory=list)      # [(code, first run time)]
    folders: list = field(default_factory=list)    # [(time, Path, [PNG paths])]
    missing_folders: list = field(default_factory=list)

    @property
    def screenshot_count(self):
        return sum(len(pngs) for _, _, pngs in self.folders)


def collect_day(day=None):
    """What was recorded for `day` (today by default): the codes without
    repeats and the evidence folders with their screenshots."""
    day = day or date.today()
    summary = DaySummary(day=day)
    seen_codes, seen_folders = set(), set()

    for run in _load(day)["runs"]:
        summary.runs.append(run)

        for code in run.get("codes", []):
            if code.upper() not in seen_codes:
                seen_codes.add(code.upper())
                summary.codes.append((code.upper(), run["time"]))

        folder = Path(run["folder"])
        if folder in seen_folders:
            continue
        seen_folders.add(folder)

        if not folder.is_dir():
            summary.missing_folders.append(folder)
            continue
        pngs = sorted(folder.glob("*.png"))
        if pngs:
            summary.folders.append((run["time"], folder, pngs))

    return summary


def new_recap_folder(day=None):
    """Create the folder of a recap run (Word document, GIMP files,
    Sanctions PDF, reviews)."""
    day = day or date.today()
    stamp = datetime.now().strftime("%H-%M-%S")
    folder = DAILY_FOLDER / f"Recap_{day:%Y-%m-%d}_{stamp}"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


# ============================================================
# WORD DOCUMENT
# ============================================================

def _picture_width_in(png_path):
    """Width (inches) that makes the screenshot fit the page."""
    from docx.image.image import Image

    image = Image.from_file(str(png_path))
    width, height = image.px_width, image.px_height
    shown_width = MAX_PICTURE_WIDTH_IN
    if width and height and shown_width * height / width > MAX_PICTURE_HEIGHT_IN:
        shown_width = MAX_PICTURE_HEIGHT_IN * width / height
    return shown_width


def code_type(code):
    return "ISIN" if len(code) == 12 else "CUSIP"


def build_word_document(path, summary, manual_codes=()):
    """Write the Word document of the day: the list of codes and every
    screenshot of the day's evidence folders, in chronological order.
    Returns the number of screenshots included."""
    from docx import Document
    from docx.shared import Inches, Pt

    document = Document()
    for section in document.sections:
        section.left_margin = section.right_margin = Inches(0.7)
        section.top_margin = section.bottom_margin = Inches(0.7)

    document.add_heading(f"Daily recap - {summary.day:%d/%m/%Y}", level=0)
    document.add_paragraph(
        f"Generated on {datetime.now():%d/%m/%Y %H:%M:%S}. "
        f"Runs recorded: {len(summary.runs)}. "
        f"Screenshots: {summary.screenshot_count}."
    )

    document.add_heading("Securities", level=1)
    rows = [(code, f"run of {time}") for code, time in summary.codes]
    rows += [(code, "manual") for code in manual_codes
             if code.upper() not in {c for c, _ in summary.codes}]
    if rows:
        table = document.add_table(rows=1, cols=3)
        table.style = "Light Grid Accent 1"
        for cell, text in zip(table.rows[0].cells, ("Code", "Type", "Source")):
            cell.text = text
        for code, source in rows:
            cells = table.add_row().cells
            cells[0].text, cells[1].text, cells[2].text = (
                code, code_type(code), source
            )
    else:
        document.add_paragraph("No securities recorded.")

    document.add_heading("Evidence screenshots", level=1)
    included = 0
    for time, folder, pngs in summary.folders:
        document.add_heading(f"{folder.name} ({time})", level=2)
        for png in pngs:
            caption = document.add_paragraph()
            run = caption.add_run(png.name)
            run.font.size = Pt(9)
            run.italic = True
            # keep the file name on the same page as its screenshot
            caption.paragraph_format.keep_with_next = True
            document.add_picture(
                str(png), width=Inches(_picture_width_in(png))
            )
            included += 1

    if not summary.folders:
        document.add_paragraph("No screenshots were found for this day.")

    document.save(str(path))
    return included
