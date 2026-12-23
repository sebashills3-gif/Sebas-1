"""End-to-end run with Bloomberg and the screen replaced by fakes."""

import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pytest  # noqa: E402

docx = pytest.importorskip("docx")
PIL = pytest.importorskip("PIL")

import bloomberg_cdr as cdr  # noqa: E402
import calendar_update as cu  # noqa: E402

FAKE_COLUMNS = {
    "UR": "Date Holiday Name\nNov 2 All Souls' Day\nDec 25 Christmas Day",
    "EG": "Jan 7 Coptic Christmas",
    "CZ": "Dec 25 Christmas Day\nDec 26 Christmas Holiday",
}


def test_run_builds_folder_and_word(tmp_path, monkeypatch):
    from PIL import Image

    state = {}
    years = []
    monkeypatch.setattr(cu, "downloads_folder", lambda: tmp_path)
    monkeypatch.setattr(cdr, "load_config", lambda: {
        "country_box": [1, 1], "year_box": [1, 1],
        "holidays_region": [0, 0, 1, 1],
    })
    monkeypatch.setattr(cdr, "select_country",
                        lambda config, code: state.update(code=code))
    monkeypatch.setattr(cdr, "select_year",
                        lambda config, year: years.append(year))

    def fake_shot(config, path):
        Image.new("RGB", (40, 20)).save(path)
        return path

    monkeypatch.setattr(cdr, "full_screenshot", fake_shot)
    monkeypatch.setattr(cdr, "scroll_list", lambda config, steps=1: None)
    monkeypatch.setattr(cdr, "scroll_list_to_top", lambda config: None)
    monkeypatch.setattr(cdr, "setup_speed", lambda config: None)
    monkeypatch.setattr(cdr, "read_holidays_column",
                        lambda config, save_to=None: FAKE_COLUMNS[state["code"]])

    cu.run(date(2026, 11, 4), cu.pick_countries("UY,EG,CZ"), start_delay=0)

    doc_path = tmp_path / "Calendar Update Noviembre" / "Calendar Update Nov 2026.docx"
    assert doc_path.exists()
    texts = [p.text for p in docx.Document(doc_path).paragraphs if p.text]
    assert texts == [
        "Czech Republic - Holiday code CZ - ",
        "Dec 25 Christmas Day",
        "Dec 26 Christmas Holiday - Saturday",
        "Egypt - Holiday code EG - Nothing to update",
        "Uruguay - Holiday code UY - ",
        "Dec 25 Christmas Day",
    ]
    csv_text = (doc_path.with_suffix(".csv")).read_bytes().decode("cp437")
    assert csv_text == (
        "Entity,Code,Date,Description\r\n"
        ",CZ,122526,Christmas Day\r\n"   # Dec 26 is Saturday: left out
        ",UY,122526,Christmas Day\r\n"
    )
    document = docx.Document(doc_path)
    assert len(document.inline_shapes) == 3
    # one country per page: a page break before every country but the first
    xml = document.element.body.xml
    assert xml.count('w:type="page"') == 2
    assert document.paragraphs[-1].text == ""  # last one holds the picture
    assert 'w:type="page"' not in document.paragraphs[-1]._p.xml
    if date.today().year == 2026:
        assert years == []  # December is still this year: no year change


def test_year_is_changed_only_once(tmp_path, monkeypatch):
    """Run in December: next month is next year; CDR keeps the year after
    the first change, so it is typed only once."""
    from PIL import Image

    years = []
    monkeypatch.setattr(cu, "downloads_folder", lambda: tmp_path)
    monkeypatch.setattr(cdr, "load_config", lambda: {
        "country_box": [1, 1], "year_box": [1, 1],
        "holidays_region": [0, 0, 1, 1],
    })
    monkeypatch.setattr(cdr, "select_country", lambda config, code: None)
    monkeypatch.setattr(cdr, "select_year",
                        lambda config, year: years.append(year))
    monkeypatch.setattr(cdr, "full_screenshot", lambda config, path: (
        Image.new("RGB", (40, 20)).save(path) or path))
    monkeypatch.setattr(cdr, "scroll_list", lambda config, steps=1: None)
    monkeypatch.setattr(cdr, "scroll_list_to_top", lambda config: None)
    monkeypatch.setattr(cdr, "setup_speed", lambda config: None)
    monkeypatch.setattr(cdr, "read_holidays_column",
                        lambda config, save_to=None: "Jan 1 New Year's Day")

    next_year = date.today().year + 1
    cu.run(date(next_year - 1, 12, 4), cu.pick_countries("UY,EG,CZ"), 0)
    assert years == [next_year]


def test_pick_countries_accepts_both_codes():
    assert [c[0] for c in cu.pick_countries("ur, ZA")] == ["ZA", "UY"]
    with pytest.raises(SystemExit):
        cu.pick_countries("XX")


def _fake_run(tmp_path, monkeypatch, shown):
    """Run Poland, Singapore and Slovakia; `shown` maps the code typed to the
    one CDR ends up showing. Returns (Word texts, CSV text)."""
    from PIL import Image

    monkeypatch.setattr(cu, "downloads_folder", lambda: tmp_path)
    monkeypatch.setattr(cdr, "load_config", lambda: {
        "country_box": [1, 1], "year_box": [1, 1],
        "holidays_region": [0, 0, 1, 1],
    })
    monkeypatch.setattr(cdr, "select_country",
                        lambda config, code: shown.get(code, code))
    monkeypatch.setattr(cdr, "select_year", lambda config, year: None)
    monkeypatch.setattr(cdr, "full_screenshot", lambda config, path: (
        Image.new("RGB", (40, 20)).save(path) or path))
    monkeypatch.setattr(cdr, "scroll_list", lambda config, steps=1: None)
    monkeypatch.setattr(cdr, "scroll_list_to_top", lambda config: None)
    monkeypatch.setattr(cdr, "setup_speed", lambda config: None)
    monkeypatch.setattr(cdr, "read_holidays_column",
                        lambda config, save_to=None: "Jan 1 New Year's Day")
    cu.run(date(2026, 12, 4), cu.pick_countries("PD,SI,SO"), 0)
    base = tmp_path / "Calendar Update Diciembre" / "Calendar Update Dec 2026"
    texts = [p.text for p in docx.Document(f"{base}.docx").paragraphs if p.text]
    return texts, Path(f"{base}.csv").read_bytes().decode("cp437")


def test_csv_uses_word_codes(tmp_path, monkeypatch):
    _, csv_text = _fake_run(tmp_path, monkeypatch, {})
    assert csv_text.splitlines()[1:] == [
        ",PL,010127,New Year's Day",
        ",SG,010127,New Year's Day",
        ",SK,010127,New Year's Day",
    ]


def test_wrong_country_is_flagged_and_left_out(tmp_path, monkeypatch, capsys):
    texts, csv_text = _fake_run(tmp_path, monkeypatch, {"SI": "SE"})
    assert ("Singapore - Holiday code SG - REVISAR: CDR quedó en SE, no en SI"
            in texts)
    assert ",SG," not in csv_text
    assert ",PL," in csv_text and ",SK," in csv_text
    assert "SG: CDR quedó en SE, no en SI" in capsys.readouterr().out


def test_unreadable_box_keeps_going_with_a_warning(tmp_path, monkeypatch,
                                                   capsys):
    _, csv_text = _fake_run(tmp_path, monkeypatch, {"SI": None})
    assert ",SG," in csv_text
    assert "capturas de: SG" in capsys.readouterr().out


@pytest.mark.parametrize("reads, result, typed", [
    (["SI"], "SI", 1),
    (["SE", "SI"], "SI", 2),
    (["SE", "SE", "SE"], "SE", 3),
    ([None], None, 1),
])
def test_select_country_retries_slower(monkeypatch, reads, result, typed):
    speeds = []
    answers = iter(reads)
    monkeypatch.setattr(cdr, "_type_in_box",
                        lambda config, xy, text, slowness=1:
                        speeds.append(slowness))
    monkeypatch.setattr(cdr, "read_country_box", lambda config: next(answers))
    assert cdr.select_country({"country_box": [1, 1]}, "SI") == result
    assert speeds == list(range(1, typed + 1))


@pytest.mark.parametrize("copied, code", [
    (" si\r\n", "SI"), ("", None), ("Jan 1 New Year", None),
])
def test_read_country_box(monkeypatch, copied, code):
    from unittest.mock import MagicMock

    monkeypatch.setitem(sys.modules, "pyautogui", MagicMock())
    monkeypatch.setitem(sys.modules, "pyperclip", MagicMock())
    monkeypatch.setattr(cdr, "_wait_clipboard", lambda clip, timeout: copied)
    assert cdr.read_country_box({"country_box": [1, 1]}) == code
