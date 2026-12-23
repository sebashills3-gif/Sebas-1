"""Calendar Update: for each country, look up its holidays of next month in
Bloomberg CDR and write them, with a screenshot, in a Word document.

Use (Bloomberg open, CDR on screen, calibrate.py already run once):
    python calendar_update.py
    python calendar_update.py --paises UR,CZ        # only some countries
    python calendar_update.py --probar-ocr foto.png # test OCR on an image
"""

import argparse
import time
from datetime import date
from pathlib import Path

import bloomberg_cdr as cdr
from calendar_logic import (
    COUNTRIES,
    SHORT_MONTHS,
    csv_name,
    csv_rows,
    document_name,
    entry_lines,
    folder_name,
    holidays_in_month,
    next_month,
    parse_holidays,
    scan_list,
    write_csv,
)


def downloads_folder():
    return Path.home() / "Downloads"


def pick_countries(selection):
    """All countries, or only the ones listed ('UR,CZ': Word or Bloomberg
    codes)."""
    if not selection:
        return COUNTRIES
    wanted = {c.strip().upper() for c in selection.split(",") if c.strip()}
    chosen = [c for c in COUNTRIES if c[0] in wanted or c[1] in wanted]
    unknown = wanted - {c[0] for c in chosen} - {c[1] for c in chosen}
    if unknown:
        raise SystemExit("Códigos desconocidos: " + ", ".join(sorted(unknown)))
    return chosen


def add_entry(doc, lines, screenshots, new_page=False):
    """One country: its lines and screenshots. Every country after the
    first starts on a new page (no blank page is left at the end)."""
    from docx.shared import Inches

    if new_page:
        doc.add_page_break()
    for line in lines:
        doc.add_paragraph(line)
    for shot in screenshots:
        doc.add_picture(str(shot), width=Inches(6.5))


def run(today, countries, start_delay, excel_text_dates=False):
    from docx import Document

    cdr.make_dpi_aware()
    config = cdr.load_config()
    cdr.check_config(config)
    cdr.setup_speed(config)

    year, month = next_month(today)
    out_dir = downloads_folder() / folder_name(today)
    shots_dir = out_dir / "capturas"
    shots_dir.mkdir(parents=True, exist_ok=True)
    doc_path = out_dir / document_name(today)
    csv_path = out_dir / csv_name(today)

    print(f"Feriados de {SHORT_MONTHS[month]} {year} -> {doc_path}")
    print(f"Tienes {start_delay} s para dejar Bloomberg (CDR) al frente.")
    print("Para abortar: mueve el mouse a una esquina de la pantalla.")
    time.sleep(start_delay)

    doc = Document()
    summary, to_review, rows, unchecked = [], [], [], []
    for number, (word_code, bbg_code, name) in enumerate(countries):
        shown = cdr.select_country(config, bbg_code)
        # CDR shows the current year; in December next month is next year.
        # Once changed, CDR keeps the year for the other countries.
        if number == 0 and year != date.today().year:
            cdr.select_year(config, year)

        if shown is None:
            unchecked.append(word_code)
        elif shown != bbg_code:
            # Another country is on screen: its holidays must not be used.
            problem = f"CDR quedó en {shown}, no en {bbg_code}"
            shot = cdr.full_screenshot(config, shots_dir / f"{word_code}_1.png")
            add_entry(doc, [f"{name} - Holiday code {word_code} - "
                            f"REVISAR: {problem}"],
                      [shot], new_page=number > 0)
            doc.save(doc_path)
            write_csv(csv_path, rows, excel_text_dates)
            summary.append(f"{word_code} ({bbg_code}): SIN LEER")
            to_review.append(f"{word_code}: {problem}; hazlo a mano "
                             "(no está en el CSV)")
            continue

        shot_number = iter(range(1, 100))
        read_number = iter(range(1, 100))
        scrolled = []

        def scroll_down():
            scrolled.append(True)
            cdr.scroll_list(config)

        all_year, shots, warnings = scan_list(
            read_page=lambda: cdr.read_holidays_column(
                config,
                save_to=shots_dir / f"{word_code}_lista_{next(read_number)}",
            ),
            scroll_down=scroll_down,
            take_shot=lambda: cdr.full_screenshot(
                config, shots_dir / f"{word_code}_{next(shot_number)}.png"
            ),
            year=year,
            month=month,
        )
        if scrolled:
            cdr.scroll_list_to_top(config)
        found = holidays_in_month(all_year, year, month)

        lines = entry_lines(word_code, name, found)
        add_entry(doc, lines, shots, new_page=number > 0)
        rows += csv_rows(word_code, found)
        doc.save(doc_path)  # saved after every country: nothing is lost
        write_csv(csv_path, rows, excel_text_dates)

        summary.append(f"{word_code} ({bbg_code}): " + (
            "; ".join(h.line() for h in found) or "Nothing to update"
        ))
        if not all_year:
            # Every country has some holiday in the year: OCR read nothing.
            warnings.append("el OCR no leyó ninguna fecha del año")
        to_review += [f"{word_code}: {w}" for w in warnings]

    if unchecked:
        to_review.append("no pude comprobar el país en CDR; compara el código "
                         "en las capturas de: " + ", ".join(unchecked))
    print("\n".join(["", "Resumen:"] + summary))
    if to_review:
        print("\nREVISAR:\n  " + "\n  ".join(to_review))
    print(f"\nListo: {doc_path}\n       {csv_path}")


def test_ocr(image_path, today):
    """Run the OCR on a saved image of the column and show what it read."""
    from PIL import Image

    config = cdr.load_config()
    year, month = next_month(today)
    text = cdr.ocr_text(Image.open(image_path), config)
    print("Texto leído:\n" + text)
    print(f"\nFeriados de {SHORT_MONTHS[month]} {year}:")
    for h in holidays_in_month(parse_holidays(text, year), year, month):
        print("  " + h.line())


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--paises", help="solo estos códigos, ej. UR,CZ")
    parser.add_argument("--fecha", help="simular otra fecha, AAAA-MM-DD")
    parser.add_argument("--espera", type=int, default=5,
                        help="segundos antes de empezar (default 5)")
    parser.add_argument("--csv-excel", action="store_true",
                        help='fecha del CSV como ="010127" para que Excel '
                             "no quite el cero")
    parser.add_argument("--probar-ocr", metavar="IMAGEN",
                        help="solo probar el OCR sobre una imagen")
    args = parser.parse_args()

    today = date.fromisoformat(args.fecha) if args.fecha else date.today()
    if args.probar_ocr:
        test_ocr(args.probar_ocr, today)
    else:
        run(today, pick_countries(args.paises), args.espera, args.csv_excel)


if __name__ == "__main__":
    main()
