"""Pure logic of the Calendar Update: dates, names, OCR text parsing and the
text of each country entry in the Word document.

Nothing here touches Bloomberg, the screen or Word, so all of it is covered
by the tests in tests/test_calendar_logic.py.
"""

import calendar
import difflib
import re
from dataclasses import dataclass
from datetime import date

# (code written in the Word, code typed in Bloomberg CDR, country name)
COUNTRIES = [
    ("AU", "AU", "Australia"),
    ("BR", "BZ", "Brazil"),
    ("CA", "CA", "Canada"),
    ("CL", "CL", "Chile"),
    ("CN", "CH", "China"),
    ("CZ", "CZ", "Czech Republic"),
    ("EG", "EG", "Egypt"),
    ("GB", "GB", "United Kingdom"),
    ("FR", "FR", "France"),
    ("DE", "GE", "Germany"),
    ("HK", "HK", "Hong Kong"),
    ("HU", "HU", "Hungary"),
    ("ID", "ID", "Indonesia"),
    ("IT", "IT", "Italy"),
    ("JP", "JN", "Japan"),
    ("MY", "MA", "Malaysia"),
    ("MX", "MX", "Mexico"),
    ("NZ", "NZ", "New Zealand"),
    ("PE", "PE", "Peru"),
    ("PH", "PH", "Philippines"),
    ("PL", "PD", "Poland"),
    ("RO", "RO", "Romania"),
    ("RU", "RU", "Russia"),
    ("SG", "SI", "Singapore"),
    ("SK", "SO", "Slovakia"),
    ("ZA", "SA", "South Africa"),
    ("ES", "SP", "Spain"),
    ("LK", "SL", "Sri Lanka"),
    ("TH", "TH", "Thailand"),
    ("TR", "TU", "Turkey"),
    ("UY", "UR", "Uruguay"),
]

SPANISH_MONTHS = [
    "", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
    "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]

# English abbreviations, the same ones Bloomberg shows ("Dec 25").
SHORT_MONTHS = [calendar.month_abbr[m] for m in range(13)]  # "", "Jan", ...
MONTH_BY_ABBR = {SHORT_MONTHS[m].lower(): m for m in range(1, 13)}

WEEKEND_NAMES = {5: "Saturday", 6: "Sunday"}

NOTHING_TO_UPDATE = "Nothing to update"


@dataclass(frozen=True)
class Holiday:
    day: date
    name: str

    @property
    def weekend_name(self):
        """'Saturday' / 'Sunday', or None on a weekday."""
        return WEEKEND_NAMES.get(self.day.weekday())

    def line(self):
        """'Dec 25 Christmas Day' or 'Dec 26 Christmas Holiday - Saturday'."""
        text = f"{SHORT_MONTHS[self.day.month]} {self.day.day} {self.name}"
        if self.weekend_name:
            text += f" - {self.weekend_name}"
        return text


# ------------------------------------------------------------------
# Dates and names
# ------------------------------------------------------------------

def next_month(today):
    """(year, month) of the month after `today`; December -> January."""
    if today.month == 12:
        return today.year + 1, 1
    return today.year, today.month + 1


def folder_name(today):
    """'Calendar Update Noviembre' (month of the run, in Spanish)."""
    return f"Calendar Update {SPANISH_MONTHS[today.month]}"


def document_name(today):
    """'Calendar Update Nov 2026.docx' (month of the run, short)."""
    return f"Calendar Update {SHORT_MONTHS[today.month]} {today.year}.docx"


# ------------------------------------------------------------------
# OCR text -> holidays
# ------------------------------------------------------------------

# "Dec 25 Christmas Day"; OCR sometimes reads digits as letters (O, S, l...)
_LINE = re.compile(r"^\s*([A-Za-z]{3})\.?\s*([0-9OoSlIiZz|]{1,2})\b\s*(.*)$")
_DIGIT_FIXES = str.maketrans(
    {"O": "0", "o": "0", "S": "5", "l": "1", "I": "1", "i": "1", "|": "1",
     "Z": "2", "z": "2"}
)


def _month_from_text(text):
    """Month number from a (possibly misread) 3-letter abbreviation."""
    key = text[:3].lower()
    if key in MONTH_BY_ABBR:
        return MONTH_BY_ABBR[key]
    close = difflib.get_close_matches(key, MONTH_BY_ABBR, n=1, cutoff=0.6)
    return MONTH_BY_ABBR[close[0]] if close else None


def _clean_name(name):
    """Remove OCR noise around the holiday name."""
    name = re.sub(r"\s+", " ", name).strip(" .,:;|_-~'\"")
    return name


def words_to_text(words):
    """Rebuild the rows of the column from OCR words.

    `words` are (x, y, height, text) with y the top of the word. OCR engines
    may return the Date and the Holiday Name of the same row as separate
    lines (there is a wide gap between them); grouping by height puts them
    back together. Returns one text line per row, top to bottom.
    """
    rows = []  # each row: [center_y, height, [(x, text), ...]]
    for x, y, height, text in sorted(words, key=lambda w: w[1] + w[2] / 2):
        center = y + height / 2
        if rows and abs(center - rows[-1][0]) < max(height, rows[-1][1]) / 2:
            rows[-1][2].append((x, text))
        else:
            rows.append([center, height, [(x, text)]])
    return "\n".join(
        " ".join(text for _, text in sorted(row[2])) for row in rows
    )


def parse_holidays(text, year):
    """Read the text of the Holidays/Events column and return the holidays.

    Each useful line looks like 'Dec 25 Christmas Day'. Header lines
    ('Date Holiday Name'), empty lines and lines that are not a valid date
    are ignored. `year` is the year selected in CDR.
    """
    holidays = []
    for raw in text.splitlines():
        match = _LINE.match(raw)
        if not match:
            continue
        month = _month_from_text(match.group(1))
        if month is None:
            continue
        try:
            day_number = int(match.group(2).translate(_DIGIT_FIXES))
            day = date(year, month, day_number)
        except ValueError:
            continue
        holidays.append(Holiday(day, _clean_name(match.group(3))))
    return holidays


def holidays_in_month(holidays, year, month):
    """Only the holidays of that month, sorted and without duplicates."""
    chosen = {
        h.day: h for h in holidays if (h.day.year, h.day.month) == (year, month)
    }
    return [chosen[d] for d in sorted(chosen)]


# ------------------------------------------------------------------
# Text of the Word entry
# ------------------------------------------------------------------

def entry_lines(word_code, country_name, holidays):
    """Lines of one country entry (the screenshot goes after them).

    - No holidays:        ['Egypt - Holiday code EG - Nothing to update']
    - With holidays:      ['Uruguay - Holiday code UY - ', '', 'Dec 25 ...']
    - Only weekend ones:  header ends with 'Nothing to update' and the dates
                          are listed anyway, marked Saturday/Sunday.
    """
    header = f"{country_name} - Holiday code {word_code} - "
    if not holidays:
        return [header + NOTHING_TO_UPDATE]
    lines = [h.line() for h in holidays]
    if all(h.weekend_name for h in holidays):
        return [header + NOTHING_TO_UPDATE, ""] + lines
    return [header, ""] + lines


# ------------------------------------------------------------------
# Long lists: reading the column page by page while scrolling
# ------------------------------------------------------------------

def scan_list(read_page, scroll_down, take_shot, year, month, max_pages=12):
    """Read the whole Holidays/Events column, scrolling when it does not fit.

    read_page()   -> OCR text of the column as it is on screen now
    scroll_down() -> scroll the column one step
    take_shot()   -> take a full screenshot, returns its path

    The screenshot of each view is taken BEFORE reading it (reading may
    select text and leave it highlighted). The first view is always kept;
    the view after a scroll only if it shows holidays of the target month
    that were not visible before. Dates already read are not repeated.

    Returns (holidays, screenshots, warnings).
    """
    seen = {}
    shots = []
    warnings = []
    previous_days = set()
    for page in range(max_pages):
        if page > 0:
            scroll_down()
        shot = take_shot()
        if page == 0:
            shots.append(shot)
        found = parse_holidays(read_page(), year)
        days = {h.day for h in found}
        new = [h for h in found if h.day not in seen]
        if page > 0:
            if not new:
                break  # end of the list: scrolling shows nothing new
            if previous_days and not days & previous_days:
                warnings.append(
                    "el scroll pudo saltarse filas (no hay fechas en común "
                    "entre dos vistas); baja scroll_clicks"
                )
            if any((h.day.year, h.day.month) == (year, month) for h in new):
                shots.append(shot)
        for h in new:
            seen[h.day] = h
        previous_days = days
        if any((d.year, d.month) > (year, month) for d in days):
            break  # the list is in date order: next month already passed
    else:
        warnings.append(f"se llegó al máximo de {max_pages} vistas")
    return [seen[d] for d in sorted(seen)], shots, warnings


# ------------------------------------------------------------------
# CSV (MS-DOS) for the upload: Entity, Code, Date, Description
# ------------------------------------------------------------------

CSV_HEADER = ["Entity", "Code", "Date", "Description"]


def csv_name(today):
    """'Calendar Update Nov 2026.csv' (same name as the Word)."""
    return document_name(today)[: -len(".docx")] + ".csv"


def csv_rows(word_code, holidays):
    """One row per holiday on a weekday: ['', 'BR', '010127', 'New Year's
    Day']. Entity stays empty; weekend holidays are left out."""
    return [
        ["", word_code, h.day.strftime("%m%d%y"), h.name]
        for h in holidays
        if not h.weekend_name
    ]


def _csv_field(value):
    value = str(value)
    if any(c in value for c in ',"\r\n'):
        return '"' + value.replace('"', '""') + '"'
    return value


def write_csv(path, rows, excel_text_dates=False):
    """Like Excel's 'CSV (MS-DOS)': commas, CRLF, OEM (cp437) encoding.
    Fields with commas or quotes are quoted.

    The file always keeps the date as 010127, but Excel, when it opens a CSV
    by double-click, turns it into the number 10127. With excel_text_dates
    the date is written as ="010127": Excel shows (and saves) 010127, but
    the raw file then has that formula, which an upload system would not
    understand.
    """
    lines = [",".join(CSV_HEADER)]
    for entity, code, day, description in rows:
        day_field = f'="{day}"' if excel_text_dates else _csv_field(day)
        lines.append(",".join([_csv_field(entity), _csv_field(code),
                               day_field, _csv_field(description)]))
    with open(path, "w", newline="", encoding="cp437", errors="replace") as f:
        f.write("\r\n".join(lines) + "\r\n")
