"""Reading a number as written in a document, and comparing it with a cell."""
import re
from dataclasses import dataclass
from decimal import Decimal

SCALES = {
    "": Decimal(1),
    "%": Decimal("0.01"), "percent": Decimal("0.01"), "per cent": Decimal("0.01"),
    "k": Decimal(10**3), "thousand": Decimal(10**3),
    "lakh": Decimal(10**5),
    "m": Decimal(10**6), "mn": Decimal(10**6), "million": Decimal(10**6),
    "crore": Decimal(10**7), "cr": Decimal(10**7),
    "b": Decimal(10**9), "bn": Decimal(10**9), "billion": Decimal(10**9),
    "tn": Decimal(10**12), "trillion": Decimal(10**12),
}

_WORDS = "|".join(sorted((s for s in SCALES if s not in ("", "%")), key=len, reverse=True))
_PLAIN = (r"[-−]?[$€£₹]?\s?(?:\d{1,3}(?:,\d{2,3})+|\d+)(?:\.\d+)?"
          rf"(?:\s?%|\s?(?:{_WORDS})\b)?")
# Accountants write negatives in brackets: (1,200)
NUMBER = rf"(?:\({_PLAIN}\)|{_PLAIN})"

# Used where the sentence template gives no words to anchor that side of the number.
# Without these, "200" would be read out of "200x", "200-250", "200 000" or "2 200".
NOT_PART_OF_MORE_BEFORE = r"(?<![\w.,])(?<!\d )"
NOT_PART_OF_MORE_AFTER = r"(?!\w)(?![.,]\d)(?!\s?[-–—]\s?\d)(?! to \d)(?! \d{3}\b)"


@dataclass
class Written:
    text: str
    value: Decimal       # in cell units: 15.8% is 0.158, $1.2m is 1200000
    half_step: Decimal   # half of the last digit shown, in the same units


def parse(text: str) -> Written | None:
    """Return the number in `text`, or None if it is not exactly one number."""
    raw = text.strip()
    if not re.fullmatch(NUMBER, raw, re.IGNORECASE):
        return None
    bracketed = raw.startswith("(")
    body = re.sub(r"[$€£₹,()]", "", raw).replace("−", "-").strip().lower()
    sign, amount, suffix = re.fullmatch(r"(-?)\s*([\d.]+)\s*(.*)", body).groups()
    number = Decimal(amount)
    if sign or bracketed:
        number = -number
    scale = SCALES[suffix]
    step = Decimal(1).scaleb(number.as_tuple().exponent)
    return Written(raw, number * scale, step * scale / 2)


def matches(written: Written, cell: float) -> bool:
    """True if `cell`, rounded to the precision shown, gives the written number."""
    return abs(written.value - Decimal(repr(cell))) <= written.half_step
