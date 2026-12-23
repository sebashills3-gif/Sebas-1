import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from calendar_logic import (  # noqa: E402
    COUNTRIES,
    Holiday,
    csv_name,
    csv_rows,
    document_name,
    entry_lines,
    folder_name,
    holidays_in_month,
    next_month,
    parse_holidays,
    scan_list,
    words_to_text,
    write_csv,
)

URUGUAY_2026 = """Date Holiday Name
Jan 1 New Year's Day
Jan 6 Epiphany
Feb 16 Carnival Monday
Apr 19 Landing Of 33 Orien
Nov 2 All Souls' Day
Dec 25 Christmas Day
"""


def test_names_november():
    today = date(2026, 11, 4)
    assert folder_name(today) == "Calendar Update Noviembre"
    assert document_name(today) == "Calendar Update Nov 2026.docx"
    assert next_month(today) == (2026, 12)


def test_next_month_december_goes_to_next_year():
    assert next_month(date(2026, 12, 11)) == (2027, 1)
    assert folder_name(date(2026, 12, 11)) == "Calendar Update Diciembre"
    assert document_name(date(2026, 12, 11)) == "Calendar Update Dec 2026.docx"


def test_parse_and_filter_month():
    found = holidays_in_month(parse_holidays(URUGUAY_2026, 2026), 2026, 12)
    assert [h.line() for h in found] == ["Dec 25 Christmas Day"]


def test_parse_ignores_header_and_keeps_truncated_names():
    holidays = parse_holidays(URUGUAY_2026, 2026)
    assert len(holidays) == 6
    assert holidays[3] == Holiday(date(2026, 4, 19), "Landing Of 33 Orien")


def test_parse_tolerates_ocr_mistakes():
    text = ("Dee 2S Christmas Day\nDec l Something.\nJan 32 Not a date\n"
            "xx\nJan6 Epiphany")
    holidays = parse_holidays(text, 2026)
    assert [h.day for h in holidays] == [
        date(2026, 12, 25), date(2026, 12, 1), date(2026, 1, 6)
    ]
    assert holidays[1].name == "Something"


def test_words_to_text_joins_date_and_name_of_same_row():
    words = [
        (300, 12, 20, "Day"), (10, 10, 20, "Dec"), (60, 11, 20, "25"),
        (200, 9, 20, "Christmas"),
        (10, 40, 20, "Dec"), (60, 41, 20, "26"), (200, 40, 20, "Boxing"),
        (290, 42, 20, "Day"),
    ]
    assert words_to_text(words) == "Dec 25 Christmas Day\nDec 26 Boxing Day"


def test_entry_with_holidays():
    holidays = [Holiday(date(2026, 12, 25), "Christmas Day")]
    assert entry_lines("UY", "Uruguay", holidays) == [
        "Uruguay - Holiday code UY - ", "", "Dec 25 Christmas Day",
    ]


def test_entry_without_holidays():
    assert entry_lines("EG", "Egypt", []) == [
        "Egypt - Holiday code EG - Nothing to update"
    ]


def test_entry_marks_weekend_days():
    # Dec 25 2026 is a Friday, Dec 26 2026 a Saturday
    holidays = [
        Holiday(date(2026, 12, 25), "Christmas Day"),
        Holiday(date(2026, 12, 26), "Christmas Holiday"),
    ]
    assert entry_lines("CZ", "Czech Republic", holidays) == [
        "Czech Republic - Holiday code CZ - ",
        "",
        "Dec 25 Christmas Day",
        "Dec 26 Christmas Holiday - Saturday",
    ]


def test_entry_only_weekend_is_nothing_to_update():
    holidays = [Holiday(date(2027, 12, 26), "Boxing Day")]  # Sunday
    assert entry_lines("GB", "United Kingdom", holidays) == [
        "United Kingdom - Holiday code GB - Nothing to update",
        "",
        "Dec 26 Boxing Day - Sunday",
    ]


def test_country_list():
    assert len(COUNTRIES) == 31
    codes = {word: bbg for word, bbg, _ in COUNTRIES}
    assert codes["UY"] == "UR" and codes["ZA"] == "SA" and codes["JP"] == "JN"
    assert (codes["PL"], codes["SG"], codes["SK"]) == ("PD", "SI", "SO")
    assert len({bbg for _, bbg, _ in COUNTRIES}) == 31


# ---- scrolling through long lists (e.g. Indonesia) ----

def _fake_screen(pages):
    """Simulates the column: each scroll moves to the next page (the last
    one stays when scrolling further)."""
    state = {"page": 0, "shots": []}

    def read_page():
        return pages[state["page"]]

    def scroll_down():
        state["page"] = min(state["page"] + 1, len(pages) - 1)

    def take_shot():
        state["shots"].append(state["page"])
        return f"shot{state['page']}.png"

    return state, read_page, scroll_down, take_shot


INDONESIA = [
    "Jan 1 New Year's Day\nFeb 17 Lunar New Year\nMar 20 Idul Fitri\n"
    "Mar 21 Idul Fitri\nMay 1 Labour Day",
    "Mar 21 Idul Fitri\nMay 1 Labour Day\nMay 14 Ascension\n"
    "Jun 1 Pancasila Day\nAug 17 Independence Day",
    "Aug 17 Independence Day\nDec 24 Christmas Eve\nDec 25 Christmas Day",
]


def test_scan_list_scrolls_until_the_end_without_duplicates():
    state, read, scroll, shot = _fake_screen(INDONESIA)
    holidays, shots, warnings = scan_list(read, scroll, shot, 2026, 12)
    assert len(holidays) == 10  # repeated rows between views counted once
    assert [h.line() for h in holidays_in_month(holidays, 2026, 12)] == [
        "Dec 24 Christmas Eve", "Dec 25 Christmas Day",
    ]
    # first view + the view where the December dates appeared
    assert shots == ["shot0.png", "shot2.png"]
    assert warnings == []


def test_scan_list_no_extra_shot_when_month_is_on_first_view():
    state, read, scroll, shot = _fake_screen(INDONESIA)
    holidays, shots, warnings = scan_list(read, scroll, shot, 2026, 3)
    assert [h.day.day for h in holidays_in_month(holidays, 2026, 3)] == [20, 21]
    assert shots == ["shot0.png"]
    assert state["page"] == 0  # May already visible: no need to scroll


def test_scan_list_short_list_scrolls_once_and_stops():
    state, read, scroll, shot = _fake_screen([URUGUAY_2026])
    holidays, shots, warnings = scan_list(read, scroll, shot, 2026, 12)
    assert len(holidays) == 6 and shots == ["shot0.png"] and warnings == []


def test_scan_list_warns_when_scroll_skips_rows():
    pages = ["Jan 1 A\nFeb 2 B", "Nov 3 C\nDec 4 D"]
    state, read, scroll, shot = _fake_screen(pages)
    holidays, shots, warnings = scan_list(read, scroll, shot, 2026, 12)
    assert len(holidays) == 4
    assert warnings and "scroll_clicks" in warnings[0]


def test_parse_clipboard_text_with_tabs_and_windows_line_ends():
    text = ("Date\tHoliday Name\r\nJan 1\tNew Year's Day   \r\n"
            "Jan 6\tEpiphany\r\n\r\nApr 25  \t Liberation Day\r\n")
    holidays = parse_holidays(text, 2027)
    assert [h.line() for h in holidays] == [
        "Jan 1 New Year's Day",  # Friday
        "Jan 6 Epiphany",
        "Apr 25 Liberation Day - Sunday",
    ]


# ---- CSV (MS-DOS) ----

def test_csv_rows_skip_weekends_and_use_mmddyy():
    japan = [
        Holiday(date(2027, 1, 1), "New Years Day"),      # Friday
        Holiday(date(2027, 1, 2), "New Years Day"),      # Saturday
        Holiday(date(2027, 1, 3), "Bank Holiday"),       # Sunday
        Holiday(date(2027, 1, 11), "Coming-of-age Day"),  # Monday
    ]
    assert csv_rows("JP", japan) == [
        ["", "JP", "010127", "New Years Day"],
        ["", "JP", "011127", "Coming-of-age Day"],
    ]
    assert csv_rows("EG", []) == []


def test_write_csv_like_excel_ms_dos(tmp_path):
    path = tmp_path / csv_name(date(2026, 12, 11))
    assert path.name == "Calendar Update Dec 2026.csv"
    write_csv(path, [["", "BR", "010127", "New Years Day"],
                     ["", "MX", "020127", "Day, with comma"]])
    assert path.read_bytes() == (
        b"Entity,Code,Date,Description\r\n"
        b",BR,010127,New Years Day\r\n"
        b',MX,020127,"Day, with comma"\r\n'
    )


def test_write_csv_excel_text_dates_keeps_leading_zero(tmp_path):
    path = tmp_path / "x.csv"
    write_csv(path, [["", "BR", "010127", "Day, with comma"]],
              excel_text_dates=True)
    assert path.read_bytes() == (
        b"Entity,Code,Date,Description\r\n"
        b',BR,="010127","Day, with comma"\r\n'
    )


# ---- waiting for Bloomberg to redraw ----

def _fake_clock(frames):
    """grab() returns the frames in order, one per 0.1 s poll."""
    import bloomberg_cdr as cdr

    t = {"now": 0.0, "i": 0}

    def sleep(seconds):
        t["now"] += seconds

    def grab():
        frame = frames[min(t["i"], len(frames) - 1)]
        t["i"] += 1
        return frame

    def wait(before, timeout=4.0, settle=0.5):
        ok = cdr.wait_until_stable(grab, before, timeout, settle,
                                   now=lambda: t["now"], sleep=sleep)
        return ok, round(t["now"], 1)

    return wait


def test_wait_goes_on_once_the_list_changed_and_settled():
    wait = _fake_clock(["old", "old", "half", "new", "new", "new", "new",
                        "new", "new", "new"])
    ok, elapsed = wait("old")
    assert ok and elapsed < 1.5  # instead of a fixed 3-4 s


def test_wait_times_out_if_nothing_changes():
    wait = _fake_clock(["old"])
    assert wait("old", timeout=2.0) == (False, 2.0)
