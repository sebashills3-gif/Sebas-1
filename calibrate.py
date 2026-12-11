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

    detected = cdr.monitor_of_point(config["country_box"])
    if detected:
        config["monitor"] = detected
    monitor = input(
        "\nPantalla que se captura para el Word (la que tiene CDR). "
        f"Detecté la {config['monitor']}: presiona Enter para usarla, "
        "o escribe otro número (0 = todas las pantallas juntas): "
    ).strip()
    if monitor:
        config["monitor"] = int(monitor)

    cdr.save_config(config)
    print(f"\nGuardado en {cdr.CONFIG_PATH}")

    print("\nPrueba de lectura de la lista (selecciona y copia):")
    text = cdr.read_holidays_column(config, save_to="prueba_lista")
    print(text)
    holidays = parse_holidays(text, date.today().year)
    print(f"\nFechas reconocidas: {len(holidays)}")
    for h in holidays:
        print("  " + h.line())
    print("\nEl texto leído quedó en prueba_lista.txt (o prueba_lista.png "
          "si se usó OCR). Deben estar todas las fechas visibles.")
    test_scroll(config, holidays)


def test_scroll(config, before):
    """Scroll the list once (use a long country, e.g. ID) and check that the
    new view shares at least one row with the previous one."""
    answer = input(
        "\nPrueba de scroll: pon en CDR un país con lista larga (ej. ID), "
        "deja la lista arriba de todo y presiona Enter (o escribe 'no'): "
    ).strip().lower()
    if answer == "no":
        return
    before = parse_holidays(cdr.read_holidays_column(config), date.today().year)
    cdr.scroll_list(config)
    after = parse_holidays(
        cdr.read_holidays_column(config, save_to="prueba_scroll"),
        date.today().year,
    )
    cdr.scroll_list_to_top(config)
    print("Antes: " + ", ".join(h.line() for h in before))
    print("Después del scroll: " + ", ".join(h.line() for h in after))
    common = {h.day for h in before} & {h.day for h in after}
    new = {h.day for h in after} - {h.day for h in before}
    if not new:
        print("La lista NO se movió: el scroll con la rueda no funciona ahí "
              "o la lista ya cabía completa.")
    elif not common:
        print(f"Se saltó filas: baja scroll_clicks (ahora "
              f"{config['scroll_clicks']}).")
    else:
        print("Scroll OK: avanza y repite al menos una fila.")
    clicks = input(f"scroll_clicks [{config['scroll_clicks']}]: ").strip()
    if clicks:
        config["scroll_clicks"] = int(clicks)
        cdr.save_config(config)


if __name__ == "__main__":
    main()
