"""Everything that touches the screen: clicks in Bloomberg CDR, screenshots
and OCR of the Holidays/Events column.

Positions come from calendar_config.json, created with calibrate.py on the
PC where it runs (they depend on resolution, Windows scaling and where the
Bloomberg panel is). Windows only.
"""

import json
import time
from pathlib import Path

from calendar_logic import words_to_text

CONFIG_PATH = Path(__file__).with_name("calendar_config.json")

DEFAULT_CONFIG = {
    # Clicks (screen pixels, x/y)
    "country_box": None,      # yellow box where the country code is typed
    "year_box": None,         # orange box with the year (2026)
    # Holidays/Events column, just the rows (no "Date / Holiday Name" title)
    "holidays_region": None,  # [left, top, right, bottom]
    # Screenshot: 1 = main monitor, 2 = second monitor..., 0 = all monitors
    "monitor": 1,
    # Mouse-wheel clicks per scroll step of the holidays list. Small enough
    # that two consecutive views share at least one row.
    "scroll_clicks": 3,
    # Seconds to wait after Enter so Bloomberg draws the new country
    "wait_after_enter": 3.0,
    # How the list is read: "clipboard" (drag-select the list, Bloomberg
    # copies it) or "ocr". With "clipboard", OCR is still used if nothing
    # gets copied.
    "read_method": "clipboard",
    # OCR engine: "windows" (built into Windows 10/11) or "tesseract"
    "ocr": "windows",
    "tesseract_cmd": r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    # How much the column is enlarged before OCR (helps with small fonts)
    "ocr_scale": 3,
}


def make_dpi_aware():
    """With Windows scaling at 125%/150% the mouse and the screenshots would
    use different pixels; this makes both use real pixels."""
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        pass


def load_config():
    config = dict(DEFAULT_CONFIG)
    if CONFIG_PATH.exists():
        config.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    return config


def save_config(config):
    CONFIG_PATH.write_text(json.dumps(config, indent=2), encoding="utf-8")


def check_config(config):
    missing = [
        k for k in ("country_box", "year_box", "holidays_region")
        if not config.get(k)
    ]
    if missing:
        raise SystemExit(
            "Falta calibrar: " + ", ".join(missing)
            + ". Corre primero: python calibrate.py"
        )


# ------------------------------------------------------------------
# Typing in Bloomberg
# ------------------------------------------------------------------

def _type_in_box(xy, text, wait):
    """Click a Bloomberg field, erase what it has, type and press Enter."""
    import pyautogui

    pyautogui.click(*xy)
    time.sleep(0.3)
    pyautogui.press("end")
    pyautogui.press("backspace", presses=10, interval=0.02)
    pyautogui.write(text, interval=0.05)
    pyautogui.press("enter")
    time.sleep(wait)


def select_country(config, bloomberg_code):
    """Type the country code (e.g. 'UR') in the yellow box of CDR."""
    _type_in_box(config["country_box"], bloomberg_code,
                 config["wait_after_enter"])


def select_year(config, year):
    """Type the year in the orange year box of CDR."""
    _type_in_box(config["year_box"], str(year), config["wait_after_enter"])


def _list_center(config):
    left, top, right, bottom = config["holidays_region"]
    return (left + right) // 2, (top + bottom) // 2


def scroll_list(config, steps=1):
    """Scroll the Holidays/Events list: steps > 0 down, < 0 up."""
    import pyautogui

    pyautogui.moveTo(*_list_center(config))
    pyautogui.scroll(-steps * config["scroll_clicks"])
    time.sleep(0.8)


def scroll_list_to_top(config):
    scroll_list(config, steps=-30)


# ------------------------------------------------------------------
# Screenshots and OCR
# ------------------------------------------------------------------

def full_screenshot(config, path):
    """Screenshot of the whole monitor, saved as PNG at `path`."""
    import mss
    import mss.tools

    with mss.mss() as sct:
        shot = sct.grab(sct.monitors[config["monitor"]])
        mss.tools.to_png(shot.rgb, shot.size, output=str(path))
    return path


def monitor_of_point(xy):
    """Number (as mss counts them, 1 = first) of the monitor containing the
    point, or None if it is outside all of them."""
    import mss

    x, y = xy
    with mss.mss() as sct:
        for number, m in enumerate(sct.monitors[1:], start=1):
            if (m["left"] <= x < m["left"] + m["width"]
                    and m["top"] <= y < m["top"] + m["height"]):
                return number
    return None


def grab_region(region):
    """PIL image of a screen region [left, top, right, bottom]."""
    import mss
    from PIL import Image

    left, top, right, bottom = region
    with mss.mss() as sct:
        shot = sct.grab({"left": left, "top": top,
                         "width": right - left, "height": bottom - top})
        return Image.frombytes("RGB", shot.size, shot.rgb)


def prepare_for_ocr(image, scale=3):
    """Bloomberg draws orange text on black: turn it into black text on
    white, enlarged, which is what OCR reads best."""
    from PIL import ImageOps

    gray = ImageOps.grayscale(image)
    gray = gray.resize((gray.width * scale, gray.height * scale))
    inverted = ImageOps.invert(gray)
    # Everything that is not clearly background becomes black text
    return inverted.point(lambda p: 255 if p > 170 else 0)


def ocr_text(image, config):
    """Text of the image, one line per row of the column."""
    clean = prepare_for_ocr(image, config.get("ocr_scale", 3))
    words = []  # (x, y, height, text)
    if config.get("ocr") == "tesseract":
        import pytesseract

        if config.get("tesseract_cmd"):
            pytesseract.pytesseract.tesseract_cmd = config["tesseract_cmd"]
        data = pytesseract.image_to_data(
            clean, config="--psm 6", output_type=pytesseract.Output.DICT
        )
        for i, text in enumerate(data["text"]):
            if text.strip():
                words.append((data["left"][i], data["top"][i],
                              data["height"][i], text.strip()))
    else:
        import winocr

        result = winocr.recognize_pil_sync(clean.convert("RGB"), "en")
        for line in result["lines"]:
            for word in line["words"]:
                box = word["bounding_rect"]
                words.append((box["x"], box["y"], box["height"], word["text"]))
    return words_to_text(words)


def copy_list_text(config):
    """Drag a rectangle over the list (Bloomberg copies the selection) and
    return the copied text; '' if nothing was copied."""
    import pyautogui
    import pyperclip

    left, top, right, bottom = config["holidays_region"]
    pyperclip.copy("")
    pyautogui.moveTo(left, top)
    pyautogui.mouseDown()
    pyautogui.moveTo(right, bottom, duration=0.6)
    pyautogui.mouseUp()
    time.sleep(0.6)
    text = pyperclip.paste() or ""
    if not text.strip():
        # Some setups need an explicit copy of the selection
        pyautogui.hotkey("ctrl", "c")
        time.sleep(0.6)
        text = pyperclip.paste() or ""
    return text


def read_holidays_column(config, save_to=None):
    """Text of the Holidays/Events column as it is on screen now.

    `save_to` (no extension) keeps what was read, for checking: .txt with
    the copied text, or .png with the image given to the OCR.
    """
    if config.get("read_method", "clipboard") == "clipboard":
        text = copy_list_text(config)
        if text.strip():
            if save_to:
                Path(f"{save_to}.txt").write_text(text, encoding="utf-8")
            return text
        print("  (no se copió nada; uso OCR)")
    image = grab_region(config["holidays_region"])
    if save_to:
        image.save(f"{save_to}.png")
    return ocr_text(image, config)
