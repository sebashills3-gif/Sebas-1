"""Creation of securities in IMPACT (screens NSEX02 to NSEX05) for the
skeletons listed in IMPACT_CONFIG (5/80, 5/85, EUR 3/01, EGP 2/03 and
8/04).

For each security: navigate with changeProgram (the first time), choose the
market and instrument of its skeleton, fill the screens with the already
cleaned data (see skeletons.py), resolve the known warnings and errors and
leave the NSEX05 screen ready. Saving is done by the person by hand, unless
auto-save is requested.
"""

import calendar
import random
import re
import time
from dataclasses import dataclass
from datetime import date, datetime

import interaction

PROGRAM = ("NSEX", "HBSI", "")
# Only the securities of these entities are CREATED; the others go through
# the whole previous flow but are not created.
ENTITIES_TO_CREATE = {"HBSI"}


PAUSE_AFTER_ENTER_S = 1.5
MAX_ENTERS_PER_SCREEN = 12
MAX_RETRIES_PER_ERROR = 2

# After an Enter, how long to wait for the next screen to be recognized
# before deciding anything (Enter is never pressed blindly on a screen that
# has not been identified: on NSEX01 an Enter with nothing selected only
# produces "SKELETON RECORD NOT FOUND", and on NSEX05 it saves).
SETTLE_TIMEOUT_S = 10
SAVE_TIMEOUT_S = 25

# NSEX06 (after saving) shows the security name and this message.
REQUEST_COMPLETED = "REQUEST COMPLETED"

# Field that identifies each screen.
SCREEN_FINGERPRINTS = (
    ("NSEX05", "ici_trailerCode"),
    ("NSEX03", "ici_informationCommonStrikePrice"),
    ("NSEX02", "ici_securityName"),
    ("SELECTION", "ici_selectMarket"),
)

FREQUENCIES = {1: "A", 2: "S", 4: "Q", 12: "M"}
MONTHS_BY_FREQUENCY = {"A": 12, "S": 6, "Q": 3, "M": 1}

# Mnemonic aliases in column A of the XLS.
ALIAS = {
    "NAME": ("NAME",),
    "ID_BB": ("ID_BB", "ID_BB_UNIQUE"),
    "ID_COMMON": ("ID_COMMON", "COMMON"),
}

# Result labels shown in the final summary.
AUTO_SAVED = "Created (auto-saved)"
CONFIRMED_SAVED = "Saved (confirmed by you)"
PREPARED = "Prepared, not saved"
FAILED = "Error"
NOT_TAKEN = "Not taken"


class ImpactError(Exception):
    pass


# ============================================================
# SECURITY DATA
# ============================================================

def _is_na(value):
    """Value Bloomberg returns when there is no data."""
    if value is None:
        return True
    return str(value).strip().upper().startswith(("#N/A", "N.A.", "N/A"))


@dataclass
class ImpactData:
    """Already cleaned values of a security, as they are entered in IMPACT."""
    security_des: str = None
    name: str = None
    isin: str = None
    cusip: str = None
    cpn: str = None
    maturity: str = None
    day_count: str = None
    year_basis: str = None
    commodity: str = None
    nickname: str = None
    series: str = None
    country: str = None
    int_acc: str = None
    issue_dt: str = None
    first_cpn: str = None
    call_dt: str = None
    call_px: str = None
    frequency: str = None
    crncy: str = None
    notices: list = None


def build_data(sec):
    """IMPACT data from an already cleaned Security (skeletons.py)."""
    row_of = {}
    for row, mnemonic in sec.mnemonics.items():
        row_of.setdefault(mnemonic.strip().upper(), row)

    notices = []

    def value(*names, keep_na=False):
        for name in names:
            row = row_of.get(name)
            if row is not None:
                v = sec.rows.get(row)
                if v is None:
                    return None
                v = str(v).strip()
                if not v or (_is_na(v) and not keep_na):
                    return None
                return v
        notices.append(f"The mnemonic {names[0]} was not found in the XLS.")
        return None

    security_des = value("SECURITY_DES")
    cusip = value("ID_CUSIP")  # the final one: the ISIN-derived one if applicable

    bb = value(*ALIAS["ID_BB"])
    common = value(*ALIAS["ID_COMMON"])
    # ID_COMMON only when ID_BB equals the CUSIP that will be entered (the
    # ISIN-derived one when applicable; otherwise the XLS ID_CUSIP).
    nickname = common if (bb is not None and bb == cusip) else bb

    # SNAT (supranational) is entered as US.
    country = value("CNTRY_OF_INCORPORATION")
    if country and country.strip().upper() == "SNAT":
        country = "US"

    series = (value("SERIES") or "").upper()

    frequency = None
    cpn_freq = value("CPN_FREQ")
    if cpn_freq is not None:
        try:
            frequency = FREQUENCIES.get(int(float(cpn_freq)))
        except ValueError:
            pass
        if frequency is None:
            notices.append(f"CPN_FREQ '{cpn_freq}' is not 1, 2, 4 or 12.")

    return ImpactData(
        security_des=security_des,
        name=value(*ALIAS["NAME"]),
        isin=value("ID_ISIN"),
        cusip=cusip,
        cpn=value("CPN", keep_na=True),
        maturity=value("MATURITY"),
        day_count=sec.derived.get("DAY COUNT"),
        year_basis=sec.derived.get("YEAR BASIS"),
        commodity=(security_des or "")[:4] or None,
        nickname=nickname,
        series=series,
        country=country,
        int_acc=value("INT_ACC_DT"),
        issue_dt=value("ISSUE_DT"),
        first_cpn=value("FIRST_CPN_DT"),
        call_dt=value("NXT_CALL_DT"),
        call_px=value("NXT_CALL_PX"),
        frequency=frequency,
        crncy=(value("CRNCY") or "").upper(),
        notices=notices,
    )


def nsex02_fields(d):
    return {
        "ici_securityName": d.security_des,
        "ici_description1": d.name,
        "ici_description4": d.isin,
        "ici_iisnCode": d.isin,
        "ici_customerIPNumber": d.cusip,
        "ici_sortCouponStrikePrice": d.cpn,
        "ici_sortMaturity": d.maturity,
        "ici_dayCount": d.day_count,
        "ici_yearBasis": d.year_basis,
        "ici_sortIssueCommodityCodePart1": d.commodity,
        "ici_nickname": d.nickname,
        "ici_description2": d.series if d.series in ("144A", "REGS") else None,
    }


def nsex03_fields(d):
    return {
        "ici_informationCommonStrikePrice": d.cpn,
        "ici_informationMaturity": d.maturity,
        "ici_countryofOrigin": d.country,
        "ici_datedDate": d.int_acc,
        "ici_issueDate": d.issue_dt,
        "ici_firstCouponDate": d.first_cpn,
        "ici_callDate": d.call_dt,
        "ici_callPrice": d.call_px,
        "ici_informationIssueCommodityCode": d.commodity,
        "ici_elig144a": "Y" if d.series == "144A" else None,
        "ici_RegS": "Y" if d.series == "REGS" else None,
        "ici_paymentFrequencyCode": d.frequency,
    }


def nsex05_fields(d):
    """Only the fields that apply; the others are not touched."""
    fields = {}
    if "HSBC" in (d.security_des or "").upper():
        fields["ici_trailerCode"] = "REP"
    if d.crncy == "USD" and (d.isin or "").upper().startswith("XS"):
        fields["ici_depositoryAccountPointer"] = "FORG"
    return fields


# ---- 5/85 (zero coupon): same as 5/80 with some differences ------------

# How many zeros go before and after the decimal point in the 5/85 security
# name (a random amount on each side, within this inclusive range).
ZERO_PAD_RANGE = (1, 5)
_RANDOM = random.Random()


def pad_zero_coupon(security_des):
    """HSBC 0 12/15/2030 -> HSBC 0000.0000 12/15/2030 (a random number of
    zeros before and after the decimal point). Returns None if the name has
    no standalone 0 to pad."""
    before = _RANDOM.randint(*ZERO_PAD_RANGE)
    after = _RANDOM.randint(*ZERO_PAD_RANGE)
    padded, count = re.subn(
        r"(?<!\S)0(?!\S)", "0" * before + "." + "0" * after,
        security_des or "", count=1,
    )
    return padded if count else None


def prepare_zero_coupon(d):
    """Adjust the data of a 5/85 before filling the screens."""
    padded = pad_zero_coupon(d.security_des)
    if padded is None:
        d.notices.append(
            f"SECURITY_DES '{d.security_des}' has no standalone 0 coupon to "
            "pad; it is entered as is."
        )
    else:
        d.security_des = padded


# Extra zeros added on each side of the decimal point each time IMPACT says
# the security name is a duplicate, and how many times it is tried.
ZERO_ADD_RANGE = (1, 3)
MAX_NAME_ATTEMPTS = 10
_PADDED_ZEROS = re.compile(r"(?<!\S)(0+)\.(0+)(?!\S)")


def add_zeros_to_name(security_des):
    """HSBC 0.0 12/12/29 -> HSBC 000.0000 12/12/29: a random number of extra
    zeros before and after the decimal point, on top of the ones already
    there. Returns None if the name has no 0.0-style coupon to grow."""
    extra_before = _RANDOM.randint(*ZERO_ADD_RANGE)
    extra_after = _RANDOM.randint(*ZERO_ADD_RANGE)

    def grow(match):
        return ("0" * (len(match.group(1)) + extra_before) + "." +
                "0" * (len(match.group(2)) + extra_after))

    grown, count = _PADDED_ZEROS.subn(grow, security_des or "", count=1)
    return grown if count else pad_zero_coupon(security_des)


def grow_zero_coupon_name(d):
    """DUPLICATE SECURITY NAME: make the 5/85 name different by adding more
    zeros to it."""
    grown = add_zeros_to_name(d.security_des)
    if grown is None:
        raise ImpactError(
            f"The duplicate security name '{d.security_des}' has no coupon "
            "made of zeros to grow."
        )
    d.security_des = grown


def nsex02_fields_zero_coupon(d):
    """Like 5/80, but the series is not entered and the sort suffix (CUSIP
    from the 3rd character to the second to last) is always entered."""
    fields = nsex02_fields(d)
    fields["ici_description2"] = None
    fields["ici_sortSuffix"] = (d.cusip or "")[2:-1] or None
    return fields


def nsex02_fields_bills(d):
    """Like 5/80, but the series is not entered. Unlike the 5/85 there is no
    sort suffix up front (it is only entered if IMPACT asks for it)."""
    fields = nsex02_fields(d)
    fields["ici_description2"] = None
    return fields


def nsex03_fields_zero_coupon(d):
    """Like 5/80, but both dates come from ISSUE_DT and the first coupon
    date, call date, call price, series flags and coupon frequency are not
    entered."""
    return {
        "ici_informationCommonStrikePrice": d.cpn,
        "ici_informationMaturity": d.maturity,
        "ici_countryofOrigin": d.country,
        "ici_datedDate": d.issue_dt,
        "ici_issueDate": d.issue_dt,
        "ici_informationIssueCommodityCode": d.commodity,
    }


def nsex05_fields_zero_coupon(d):
    """Like 5/80, but the trailer code is always REP."""
    fields = nsex05_fields(d)
    fields["ici_trailerCode"] = "REP"
    return fields


@dataclass(frozen=True)
class ImpactConfig:
    """How each skeleton is created in IMPACT. The field builders default to
    the 5/80 ones."""
    market: str
    instrument: str
    currency: str = None        # ici_selectCurrency box; None = not touched
    fills_nsex05: bool = True   # False: nothing is entered in NSEX05
    nsex02: object = nsex02_fields
    nsex03: object = nsex03_fields
    nsex05: object = nsex05_fields
    prepare: object = None      # function(data) run before filling
    # function(data) that changes the name when IMPACT answers "DUPLICATE
    # SECURITY NAME NOT ALLOWED" while saving; None = not handled
    on_duplicate_name: object = None


# Skeletons IMPACT knows how to create (the key is the name used in
# skeletons.SKELETONS).
IMPACT_CONFIG = {
    "5/80": ImpactConfig(market="5", instrument="80"),
    "5/85": ImpactConfig(
        market="5", instrument="85",
        nsex02=nsex02_fields_zero_coupon,
        nsex03=nsex03_fields_zero_coupon,
        nsex05=nsex05_fields_zero_coupon,
        prepare=prepare_zero_coupon,
        on_duplicate_name=grow_zero_coupon_name,
    ),
    "8/04": ImpactConfig(market="8", instrument="04"),
    # EGP 2/03: filled like 5/85 but without the sort suffix and without the
    # zeros in the name (it is not an HSBC bond), and nothing in NSEX05.
    "EGP 2/03": ImpactConfig(
        market="2", instrument="03", currency="EGP", fills_nsex05=False,
        nsex02=nsex02_fields_bills,
        nsex03=nsex03_fields_zero_coupon,
    ),
    "EUR 3/01": ImpactConfig(
        market="3", instrument="01", currency="EUR", fills_nsex05=False
    ),
}


# ============================================================
# PAGE ACCESS
# ============================================================

def _selector(name):
    return f'[name="{name}"], [id="{name}"]'


def _find_field(page, name):
    """Field by name or id, in the page and in all its iframes."""
    for frame in page.frames:
        try:
            matches = frame.locator(_selector(name))
            if matches.count():
                return matches.first
        except Exception:
            continue
    return None


def _wait_for_field(page, name, timeout_s=15):
    start_time = time.time()
    while True:
        input_field = _find_field(page, name)
        if input_field is not None:
            return input_field
        if time.time() - start_time >= timeout_s:
            return None
        time.sleep(0.5)


def set_value(page, name, value):
    """Write the value into the field (None leaves it empty)."""
    input_field = _wait_for_field(page, name)
    if input_field is None:
        raise ImpactError(f"The field {name} was not found on the page.")

    text = "" if value is None else str(value)
    if input_field.evaluate("e => e.tagName") == "SELECT":
        input_field.select_option(text)
    else:
        input_field.fill(text)


def fill_fields(page, fields):
    for name, value in fields.items():
        set_value(page, name, value)


def _wait_page_ready(page, timeout_ms=15000):
    for state in ("domcontentloaded", "load"):
        try:
            page.wait_for_load_state(state, timeout=timeout_ms)
        except Exception:
            pass


def enter(page, anchor_field=None):
    """Press Enter (from a field of the screen, if given) and wait."""
    input_field = _find_field(page, anchor_field) if anchor_field else None
    if input_field is not None:
        input_field.press("Enter")
    else:
        page.keyboard.press("Enter")
    time.sleep(PAUSE_AFTER_ENTER_S)
    _wait_page_ready(page)


def read_text(page):
    parts = []
    for frame in page.frames:
        try:
            parts.append(frame.locator("body").inner_text(timeout=5000))
        except Exception:
            continue
    return "\n".join(parts)


def current_screen(page):
    """NSEX02, NSEX03, NSEX05, SELECTION (by their fields), NSEX06 (by its
    "Request Completed" message) and NSEX04 only if its name appears in the
    text; None if not recognized."""
    for name, input_field in SCREEN_FINGERPRINTS:
        if _find_field(page, input_field) is not None:
            return name

    text = read_text(page).upper()
    if REQUEST_COMPLETED in text:
        return "NSEX06"

    matched = re.search(r"NSEX0[1-6]", text)
    return matched.group(0) if matched else None


def _wait_until_settled(page, timeout_s=SETTLE_TIMEOUT_S, stable_polls=3):
    """Wait (without pressing anything) until the page has finished loading:
    it has text and the text stops changing. Used for NSEX04, which has no
    field or message of its own to be recognized by."""
    start_time = time.time()
    previous = None
    equal = 0
    while time.time() - start_time < timeout_s:
        interaction.check_cancel()
        text = read_text(page).strip()
        equal = equal + 1 if (text and text == previous) else 0
        previous = text
        if equal >= stable_polls:
            return
        time.sleep(0.5)


def _wait_for_known_screen(page, timeout_s=SETTLE_TIMEOUT_S):
    """Wait (without pressing anything) until the page is recognized.
    Returns the screen name, or None if it never was."""
    start_time = time.time()
    while True:
        interaction.check_cancel()
        screen = current_screen(page)
        if screen is not None or time.time() - start_time >= timeout_s:
            return screen
        time.sleep(0.5)


def wait_for_screen(page, name, timeout_s=30):
    start_time = time.time()
    while time.time() - start_time < timeout_s:
        if current_screen(page) == name:
            return
        time.sleep(0.5)
    raise ImpactError(
        f"The screen {name} was not reached "
        f"(current screen: {current_screen(page)})."
    )


# ============================================================
# NAVIGATION
# ============================================================

def go_to_selection(page):
    """Run changeProgram in the frame that defines it and wait for the
    market and instrument selection screen."""
    for frame in page.frames:
        try:
            defined = frame.evaluate("typeof changeProgram") == "function"
        except Exception:
            continue
        if defined:
            try:
                frame.evaluate(
                    "([a, b, c]) => changeProgram(a, b, c)", list(PROGRAM)
                )
            except Exception as error:  # the page may navigate when calling it
                if "context was destroyed" not in str(error).lower() \
                        and "navigation" not in str(error).lower():
                    raise
            break
    else:
        raise ImpactError("changeProgram was not found on the IMPACT page.")

    if _wait_for_field(page, "ici_selectMarket", timeout_s=30) is None:
        raise ImpactError("The market selection screen did not appear.")


def _four_digit_year(text):
    """ISSUER 5.0 12/03/26 -> ISSUER 5.0 12/03/2026."""
    return re.sub(r"(\d{1,2}/\d{1,2}/)(\d{2})(?!\d)", r"\g<1>20\2", text or "")


def _subtract_months(dt, months):
    idx = dt.year * 12 + (dt.month - 1) - months
    year_value, month_value = divmod(idx, 12)
    month_value += 1
    day_value = min(dt.day, calendar.monthrange(year_value, month_value)[1])
    return date(year_value, month_value, day_value)


# --- Known errors: error text -> fix ------------------------------------

def _fix_duplicate_sort(page, d):
    """Sort suffix = CUSIP without its first 2 and last characters, and a
    4-digit year in the name. The date with a 2-digit year may be in the
    security name (ici_securityName) or in description1, so both are
    fixed."""
    set_value(page, "ici_sortSuffix", (d.cusip or "")[2:-1])

    d.security_des = _four_digit_year(d.security_des)
    set_value(page, "ici_securityName", d.security_des)

    d.name = _four_digit_year(d.name)
    set_value(page, "ici_description1", d.name)


def _fix_commodity(page, d):
    d.commodity = (d.name or "")[:4]
    set_value(page, "ici_sortIssueCommodityCodePart1", d.commodity)


def _fix_nickname(page, d):
    d.nickname = None
    set_value(page, "ici_nickname", None)


def _fix_coupon(page, d):
    d.cpn = "0"
    set_value(page, "ici_sortCouponStrikePrice", "0")


def _fix_next_to_last_coupon(page, d):
    months = MONTHS_BY_FREQUENCY.get(d.frequency)
    if months is None or not d.maturity:
        raise ImpactError(
            "NEXT TO LAST COUPON DATE cannot be calculated "
            "(MATURITY or a valid CPN_FREQ is missing)."
        )
    maturity_date = datetime.strptime(d.maturity, "%m%d%Y").date()
    set_value(
        page,
        "ici_nextToLastCouponDate",
        _subtract_months(maturity_date, months).strftime("%m%d%Y"),
    )


NSEX02_ERRORS = {
    "DUPLICATE SORT SEQUENCE NOT ALLOWED": _fix_duplicate_sort,
    "INVALID ISSUE/COMMODITY CODE ENTRY": _fix_commodity,
    "DUPLICATE NICKNAME NOT ALLOWED": _fix_nickname,
    "INVALID COUPON/STRIKE PRICE": _fix_coupon,
}

NSEX03_ERRORS = {
    "NEXT TO LAST COUPON DATE ENTRY REQUIRED": _fix_next_to_last_coupon,
}


def advance(page, origin, destination, errors, data, anchor_field=None):
    """Press Enter until `destination` is reached: repeat on warnings and fix
    the known errors. An unknown error (or one that does not get fixed)
    stops the security with ImpactError."""
    repetitions = {}

    for _ in range(MAX_ENTERS_PER_SCREEN):
        interaction.check_cancel()
        enter(page, anchor_field)
        screen = current_screen(page)

        if screen == destination:
            return
        if destination == "NSEX04" and screen not in (origin, "NSEX05"):
            # NSEX04 has no fields of its own to recognize it by: it is
            # enough that the page changed, but wait until it has finished
            # loading so the next Enter is not pressed on a loading page.
            _wait_until_settled(page)
            return
        if screen is None:
            # The next screen is still loading: wait for it instead of
            # pressing Enter again.
            screen = _wait_for_known_screen(page)
            if screen == destination:
                return

        messages = re.findall(r"ERROR:?\s*([^\n\r]+)", read_text(page).upper())
        if not messages:
            continue  # warning: press Enter again

        for message in messages:
            for pattern, fix in errors.items():
                if pattern in message:
                    repetitions[pattern] = repetitions.get(pattern, 0) + 1
                    if repetitions[pattern] > MAX_RETRIES_PER_ERROR:
                        raise ImpactError(
                            f"The error '{pattern}' keeps appearing after "
                            "fixing it."
                        )
                    fix(page, data)
                    break
            else:
                raise ImpactError(f"Unhandled error in {origin}: {message}")

    raise ImpactError(f"Could not advance from {origin} to {destination}.")


# ============================================================
# CREATING ONE SECURITY
# ============================================================

def _fill_selection(page, config):
    """Fill the currency (if the skeleton has one), market and instrument
    boxes of the selection screen (NSEX01)."""
    if config.currency:
        set_value(page, "ici_selectCurrency", config.currency)
    set_value(page, "ici_selectMarket", config.market)
    set_value(page, "ici_selectInstrument", config.instrument)


def _wait_for_save_result(page, text_before, timeout_s=SAVE_TIMEOUT_S):
    """After pressing Enter on NSEX05, wait (pressing nothing) for the
    result. Returns:
      "completed"  NSEX06 is showing ("Request Completed")
      "selection"  IMPACT is already back on the selection screen
      "warning"    NSEX05 reloaded with a message (press Enter again)
      ("error", text)  NSEX05 (or NSEX02) shown with an error
      "timeout"    nothing happened within `timeout_s`
    """
    start_time = time.time()
    stable_polls = 0
    last_text = None

    while time.time() - start_time < timeout_s:
        interaction.check_cancel()
        screen = current_screen(page)

        if screen == "NSEX06":
            return "completed"
        if screen == "SELECTION":
            return "selection"

        if screen in ("NSEX05", "NSEX02"):
            text = read_text(page).upper()
            errors = re.findall(r"ERROR:?\s*([^\n\r]+)", text)
            if errors:
                return ("error", errors[0].strip())

        if screen == "NSEX05":
            # A warning is the same screen reloaded with a new message.
            changed = text != text_before.upper()
            stable_polls = stable_polls + 1 if (changed and text == last_text) else 0
            last_text = text
            if stable_polls >= 2:
                return "warning"

        time.sleep(0.5)

    return "timeout"


def save_automatically(page, d):
    """Save the security: Enter on NSEX05 (repeated only if IMPACT shows a
    warning), recognize NSEX06 by its "Request Completed" message, then
    exactly ONE Enter on NSEX06 to go back to the selection screen (NSEX01).

    Enter is only pressed on a screen that was identified, and never on
    NSEX01: there an Enter with nothing selected gives "SKELETON RECORD NOT
    FOUND".

    Returns "saved", or "duplicate_name" if IMPACT sent the user back to
    NSEX02 saying the security name already exists (the caller changes the
    name and tries again).
    """
    outcome = None

    for _ in range(MAX_ENTERS_PER_SCREEN):
        interaction.check_cancel()
        if current_screen(page) != "NSEX05":
            raise ImpactError(
                "Auto-save: NSEX05 is not on screen, so Enter was not pressed."
            )

        text_before = read_text(page)
        enter(page, "ici_trailerCode")
        outcome = _wait_for_save_result(page, text_before)

        if outcome == "warning":
            continue
        break
    else:
        raise ImpactError("Auto-save: NSEX05 kept showing warnings.")

    if isinstance(outcome, tuple):
        if "DUPLICATE SECURITY NAME" in outcome[1].upper():
            return "duplicate_name"
        raise ImpactError(f"Unhandled error when saving: {outcome[1]}")
    if outcome == "timeout":
        raise ImpactError(
            "Auto-save: IMPACT did not answer after pressing Enter on NSEX05."
        )

    if outcome == "completed":
        text = read_text(page).upper()
        name = (d.security_des or "").upper()
        if name and name not in text:
            print(f"Warning: NSEX06 does not show the security name {name}.")
        print(f"NSEX06: Request Completed ({d.security_des}).")

        # One Enter, no more: it takes IMPACT back to NSEX01. NSEX01 is not
        # verified: it is assumed (the next security starts by filling the
        # selection fields, which wait for the page by themselves).
        enter(page)
        print("NSEX06: Enter pressed; assuming the next page is NSEX01.")

    return "saved"


def _fill_screens(page, config, d, only_name=False):
    """Fill NSEX02 to NSEX05, starting from NSEX02.

    With `only_name` (going through the screens again after IMPACT sent the
    user back to NSEX02 because of a duplicate name) only the security name
    is written: IMPACT keeps everything else, so nothing else is touched and
    the screens are just passed with Enter.
    """
    if only_name:
        set_value(page, "ici_securityName", d.security_des)
    else:
        fill_fields(page, config.nsex02(d))
    advance(page, "NSEX02", "NSEX03", NSEX02_ERRORS, d,
            anchor_field="ici_securityName")

    if not only_name:
        fill_fields(page, config.nsex03(d))
    advance(page, "NSEX03", "NSEX04", NSEX03_ERRORS, d,
            anchor_field="ici_informationCommonStrikePrice")

    advance(page, "NSEX04", "NSEX05", {}, d)

    wait_for_screen(page, "NSEX05")
    if config.fills_nsex05 and not only_name:
        fill_fields(page, config.nsex05(d))


def create_security(page, sec, already_on_selection=False, auto_save=False):
    """Fill NSEX02 to NSEX05 for a security of a skeleton in IMPACT_CONFIG
    and leave the last screen unsaved (or, with `auto_save`, save it by
    pressing Enter on NSEX05 and NSEX06). Returns the notices about missing
    data (list).

    With `already_on_selection` the page is assumed to already be on the
    selection screen (it is not verified) and it goes straight to entering
    the currency, market and instrument; if those boxes are not found it
    navigates with changeProgram and tries once more. Otherwise it navigates
    with changeProgram first.
    """
    config = IMPACT_CONFIG[sec.skeleton]
    d = build_data(sec)
    if config.prepare:
        config.prepare(d)

    if not already_on_selection:
        go_to_selection(page)
    try:
        _fill_selection(page, config)
    except ImpactError:
        if not already_on_selection:
            raise
        # The selection screen that was assumed is not there: navigate to it
        # and try once more.
        go_to_selection(page)
        _fill_selection(page, config)
    enter(page, "ici_selectInstrument")
    wait_for_screen(page, "NSEX02")

    _fill_screens(page, config, d)

    if auto_save:
        for attempt in range(1, MAX_NAME_ATTEMPTS + 1):
            if save_automatically(page, d) == "saved":
                break

            if config.on_duplicate_name is None:
                raise ImpactError(
                    "Unhandled error when saving: DUPLICATE SECURITY NAME "
                    "NOT ALLOWED"
                )
            # IMPACT sent us back to NSEX02: change only the name and pass
            # through the screens again (the other fields are kept).
            config.on_duplicate_name(d)
            print(
                f"DUPLICATE SECURITY NAME: trying '{d.security_des}' "
                f"(attempt {attempt + 1})."
            )
            _fill_screens(page, config, d, only_name=True)
        else:
            raise ImpactError(
                "The security name is still a duplicate after "
                f"{MAX_NAME_ATTEMPTS} attempts."
            )

    return d.notices


# ============================================================
# FLOW
# ============================================================

def _label(sec):
    isin = sec.rows.get(21)
    return str(isin) if isin else f"column {sec.column}"


def process_securities_in_impact(page, securities, auto_save=False):
    """Create in IMPACT the securities of the skeletons in IMPACT_CONFIG
    (5/80, 5/85, EUR 3/01, EGP 2/03 and 8/04), one by one.

    By default it leaves each one ready on NSEX05 and waits for the person
    to save it by hand. With `auto_save` it presses Enter to save it (NSEX05
    and NSEX06) and moves on to the next one without asking. At the end it
    prints which securities were taken and which were not.
    """
    results = []   # (status, label, detail)
    pending = []

    for sec in securities:
        if sec.skeleton not in IMPACT_CONFIG:
            results.append(
                (NOT_TAKEN, _label(sec),
                 f"does not meet any skeleton ({', '.join(IMPACT_CONFIG)})")
            )
        elif sec.block_reason:
            results.append((NOT_TAKEN, _label(sec), sec.block_reason))
        elif not sec.entities & ENTITIES_TO_CREATE:
            entities = ", ".join(sorted(sec.entities)) or "no entity"
            results.append(
                (NOT_TAKEN, _label(sec),
                 f"entity {entities}: only {sorted(ENTITIES_TO_CREATE)} are created")
            )
        else:
            pending.append(sec)

    stop = False
    # After saving a security IMPACT goes back to the selection screen, and
    # from there changeProgram is no longer needed (nor available).
    on_selection = False
    for i, sec in enumerate(pending, start=1):
        label = _label(sec)

        if stop:
            results.append((NOT_TAKEN, label, "process interrupted"))
            continue

        interaction.check_cancel()
        interaction.step(
            "impact", f"Creating security {i} of {len(pending)}: {label}"
        )
        print()
        print("=" * 60)
        print(f"IMPACT: security {i} of {len(pending)} - {label} "
              f"[{sec.skeleton}]")
        print("=" * 60)

        try:
            notices = create_security(
                page,
                sec,
                already_on_selection=on_selection,
                auto_save=auto_save,
            )

        except Exception as error:
            print(f"The security could not be prepared: {error}")
            results.append((FAILED, label, str(error)))
            on_selection = False
            continue

        for notice in notices:
            print(f"Warning: {notice}")

        if auto_save:
            print("Security saved automatically.")
            results.append((AUTO_SAVED, label, ""))
            on_selection = True
            continue

        print()
        print("Security ready on NSEX05. Review it and save it by hand in IMPACT.")
        answer = interaction.ask_choice(
            f"{label} [{sec.skeleton}] is ready on NSEX05. "
            "Review it and save it by hand in IMPACT.",
            [
                ("saved", "I saved it", ""),
                ("skip", "I did not save it (skip)", "n"),
                ("stop", "Stop", "q"),
            ],
        )

        on_selection = False
        if answer == "stop":
            results.append((NOT_TAKEN, label, "interrupted by you"))
            stop = True
        elif answer == "skip":
            results.append((PREPARED, label, ""))
        else:
            results.append((CONFIRMED_SAVED, label, ""))
            on_selection = True

    print()
    print("=" * 60)
    print("IMPACT SUMMARY")
    print("=" * 60)
    for status in (AUTO_SAVED, CONFIRMED_SAVED, PREPARED, FAILED, NOT_TAKEN):
        group = [r for r in results if r[0] == status]
        if not group:
            continue
        print(f"{status}: {len(group)}")
        for _, label, detail in group:
            print(f"  - {label}" + (f"  ({detail})" if detail else ""))

    interaction.emit("impact_results", results)
    return results
