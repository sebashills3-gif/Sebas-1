import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from calendar_logic import (  # noqa: E402
    COUNTRIES,
    Holiday,
    document_name,
    entry_lines,
    folder_name,
    holidays_in_month,
    next_month,
    parse_holidays,
    words_to_text,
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
    assert codes["UY"] == "UR" and codes["ZS"] == "SA" and codes["JP"] == "JN"
    assert len({bbg for _, bbg, _ in COUNTRIES}) == 31
