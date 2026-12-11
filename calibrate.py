"""Save, once per PC, where the CDR boxes and the Holidays/Events column are.

Open Bloomberg CDR on the panel and monitor you will use, then run
    python calibrate.py
and follow the instructions: put the mouse on each point (do not click)
and press Enter in this window. The result goes to calendar_config.json.
Run it again if you change resolution, Windows scaling or move the panel.
"""

from datetime import date

import bloomberg_cdr as cdr
from calendar_logic import parse_holidays


def ask_point(text):
    import pyautogui

    input(f"\n{text}\n  Pon el mouse ahí (sin hacer clic) y presiona Enter aquí... ")
    x, y = pyautogui.position()
    print(f"  -> ({x}, {y})")
    return [x, y]


def main():
    cdr.make_dpi_aware()
    config = cdr.load_config()

    config["country_box"] = ask_point(
        "1/4 Cuadro AMARILLO donde se escribe el país (ej. donde dice UR)."
    )
    config["year_box"] = ask_point(
        "2/4 Cuadro NARANJA del año (donde dice 2026)."
    )
    left, top = ask_point(
        "3/4 Esquina SUPERIOR IZQUIERDA de la lista de feriados: justo "
        "debajo del título 'Date', a la izquierda de 'Jan 1'."
    )
    right, bottom = ask_point(
        "4/4 Esquina INFERIOR DERECHA de la lista: a la derecha de los "
        "nombres y abajo de todo, donde termina el área de la lista."
    )
    config["holidays_region"] = [left, top, right, bottom]

    monitor = input(
        "\nMonitor para la captura completa (1 = principal, 2 = segundo, "
        f"0 = todos) [{config['monitor']}]: "
    ).strip()
    if monitor:
        config["monitor"] = int(monitor)

    cdr.save_config(config)
    print(f"\nGuardado en {cdr.CONFIG_PATH}")

    print("\nPrueba del OCR con lo que hay ahora en pantalla:")
    text = cdr.read_holidays_column(config, save_to="prueba_columna.png")
    print(text)
    holidays = parse_holidays(text, date.today().year)
    print(f"\nFechas reconocidas: {len(holidays)}")
    for h in holidays:
        print("  " + h.line())
    print("\nRevisa prueba_columna.png: debe verse solo la lista de feriados, "
          "completa y sin cortar letras.")


if __name__ == "__main__":
    main()
