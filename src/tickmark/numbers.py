"""Parse numbers and periods out of slide text.

A number on a slide is never just a float. "$4.2bn" means "somewhere between
4.15bn and 4.25bn, in dollars". We keep everything needed to compare it
fairly with a model cell: the shown value, the decimals shown, the scale and
the kind (currency, percent, multiple, bps, plain number).
"""

from __future__ import annotations

import re
from dataclasses import dataclass

SCALE_WORDS = {
    "k": 1e3, "K": 1e3, "thousand": 1e3, "thousands": 1e3, "000s": 1e3,
    "m": 1e6, "M": 1e6, "mm": 1e6, "MM": 1e6, "mn": 1e6, "million": 1e6, "millions": 1e6,
    "b": 1e9, "B": 1e9, "bn": 1e9, "BN": 1e9, "billion": 1e9, "billions": 1e9,
    "t": 1e12, "T": 1e12, "tn": 1e12, "trillion": 1e12, "trillions": 1e12,
}

KIND_SUFFIX = {"%": "percent", "bps": "bps", "bp": "bps", "x": "multiple", "×": "multiple"}

_NUM_RE = re.compile(
    r"""
    (?<![\w.,])
    (?P<approx>~)?
    (?P<lparen>\()?
    (?P<sign>[-–−+])?
    (?P<cur>US\$|[$€£¥])?
    (?P<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)
    (?P<rparen>\))?
    (?:\s?(?P<suffix>%|bps|bp|x|×|mm|MM|mn|bn|BN|tn|million|billion|thousand|trillion|[kKmMbBT]))?
    (?![\w])
    """,
    re.X,
)

# Periods: FY2026, FY26, 2026E, CY25, LTM, Q3-26, 3Q26, 1H25, Dec-25 ...
_PERIOD_RE = re.compile(
    r"""
    (?<![\w])(?:
        (?P<fy>FY|CY)\s?'?(?P<fyy>\d{4}|\d{2})(?P<fysfx>[AEPFB])?
      | (?P<q>Q(?P<qn>[1-4])|(?P<qn2>[1-4])Q)[\s'’-]?(?P<qy>\d{4}|\d{2})(?P<qsfx>[AEPFB])?
      | (?P<h>H(?P<hn>[12])|(?P<hn2>[12])H)[\s'’-]?(?P<hy>\d{4}|\d{2})
      | (?P<yr>(?:19|20)\d{2})(?P<yrsfx>[AEPFB])?
      | (?P<mon>Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?[\s'’-]?(?P<my>\d{4}|\d{2})
      | (?P<roll>LTM|NTM|TTM)
    )(?![\w])
    """,
    re.X,
)

_SCALE_HINT_RE = re.compile(
    r"""(?:
        in\s+(?P<w1>thousands|millions|billions|trillions)
      | \(\s*(?:US)?[$€£¥]?\s?(?P<w2>k|m|mm|mn|bn|b|000s)\s*\)
      | (?:US)?[$€£¥]\s?(?P<w3>k|m|mm|mn|bn|b)\b
    )""",
    re.X | re.I,
)


def _full_year(two_or_four: str) -> int:
    y = int(two_or_four)
    return y + 2000 if y < 100 else y


def normalize_period(text: str) -> str | None:
    """Return a canonical period ("FY2026", "Q3 2026", "H1 2025", "LTM") or None."""
    m = _PERIOD_RE.search(str(text))
    if not m:
        return None
    return _canon(m)


def _canon(m: re.Match) -> str:
    if m.group("fy"):
        return f"FY{_full_year(m.group('fyy'))}"
    if m.group("q"):
        n = m.group("qn") or m.group("qn2")
        return f"Q{n} {_full_year(m.group('qy'))}"
    if m.group("h"):
        n = m.group("hn") or m.group("hn2")
        return f"H{n} {_full_year(m.group('hy'))}"
    if m.group("mon"):
        return f"{m.group('mon')[:3].title()} {_full_year(m.group('my'))}"
    if m.group("yr"):
        return f"FY{int(m.group('yr'))}"
    return m.group("roll").upper()


def find_periods(text: str) -> list[tuple[int, int, str]]:
    """All (start, end, canonical) period mentions in text."""
    return [(m.start(), m.end(), _canon(m)) for m in _PERIOD_RE.finditer(text)]


def scale_hint(text: str) -> float | None:
    """Scale stated in a header like "($ in millions)" or "Revenue ($m)"."""
    m = _SCALE_HINT_RE.search(text or "")
    if not m:
        return None
    word = (m.group("w1") or m.group("w2") or m.group("w3")).lower()
    return SCALE_WORDS.get(word, SCALE_WORDS.get(word.rstrip("s")))


@dataclass
class Num:
    raw: str
    shown: float          # value as displayed, sign applied, before scale
    decimals: int         # digits shown after the decimal point
    kind: str             # currency | percent | multiple | bps | number
    scale: float | None   # explicit scale on the token itself (bn, m ...), else None
    start: int = 0
    end: int = 0
    approx: bool = False

    def canonical(self, context_scale: float | None = None) -> tuple[float, float]:
        """(value, tolerance) in canonical units.

        currency/number -> absolute units; percent and bps -> fraction; multiple -> raw.
        Tolerance is half a unit of the last shown digit (what rounding allows).
        """
        half = 0.5 * 10 ** (-self.decimals)
        if self.approx:
            half *= 2
        if self.kind == "percent":
            return self.shown / 100, half / 100
        if self.kind == "bps":
            return self.shown / 10_000, half / 10_000
        if self.kind == "multiple":
            return self.shown, half
        s = self.scale or context_scale or 1.0
        return self.shown * s, half * s


def parse_numbers(text: str, *, in_table: bool = False) -> list[Num]:
    """Extract numbers from a string, skipping years, periods and footnote markers."""
    if not text:
        return []
    masked = list(text)
    for s, e, _ in find_periods(text):
        masked[s:e] = " " * (e - s)
    masked_text = "".join(masked)

    out: list[Num] = []
    for m in _NUM_RE.finditer(masked_text):
        num_s = m.group("num")
        lp, rp = m.group("lparen"), m.group("rparen")
        suffix = m.group("suffix")
        cur = m.group("cur")
        value = float(num_s.replace(",", ""))
        decimals = len(num_s.split(".")[1]) if "." in num_s else 0

        # Footnote markers like (1) and bare small integers in prose.
        if lp and rp and not cur and not suffix and decimals == 0 and value < 10 and "," not in num_s:
            continue
        if not in_table and not cur and not suffix and decimals == 0 and "," not in num_s and value < 10:
            continue

        negative = bool(lp and rp) or (m.group("sign") in ("-", "–", "−"))
        if negative:
            value = -value
        kind = "number"
        scale = None
        if suffix in KIND_SUFFIX:
            kind = KIND_SUFFIX[suffix]
        elif suffix:
            scale = SCALE_WORDS.get(suffix)
        if cur and kind == "number":
            kind = "currency"
        out.append(Num(
            raw=m.group(0).strip(), shown=value, decimals=decimals, kind=kind,
            scale=scale, start=m.start(), end=m.end(), approx=bool(m.group("approx")),
        ))
    return out
