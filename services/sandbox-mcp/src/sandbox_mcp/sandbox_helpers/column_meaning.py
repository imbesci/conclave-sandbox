from __future__ import annotations

import re

from sandbox_mcp.sandbox_helpers.cells import _excel_fmt
from sandbox_mcp.sandbox_helpers.formula_rules import _RATIO_FORMATS


def _is_ratio_format(spec: str | None) -> bool:
    if not spec:
        return False
    if spec in _RATIO_FORMATS:
        return True
    nf = _excel_fmt(spec) or spec
    low = nf.lower()
    if "%" in nf or "bps" in low:
        return True
    stripped = re.sub(r"\\(.)", r"\1", low).replace('"', "")
    return bool(re.search(r"0(?:\.0+)?\s*x(?:\s|$|;)", stripped))


_NAMES_ROWS_RE = re.compile(
    r"(?:(?:fiscal|calendar|reporting|vintage|maturity|founding|as of)\s+)?(?:years?|fy|cy|yrs?|quarters?|qtrs?|months?|weeks?|dates?|periods?"
    r"|vintages?|rank(?:ing)?|ids?|nos?\.?|#|codes?|cusip|isin|zip(?: code)?)",
    re.IGNORECASE,
)


_YEAR_WORD_RE = re.compile(
    r"(?<![a-z])(?:years?|yrs?|fy|vintages?|maturit(?:y|ies)|founded|built|established|since|due|expir(?:y|es|ation))(?![a-z]| ?\d)",
    re.IGNORECASE,
)


_RATE_NAME_RE = re.compile(
    r"%|\(x\)|(?<![a-z])(?:multiples?|ratios?|leverage|coverage|margins?|rates?|yields?|spreads?|average|avg|mean|median|irr|moic|tvpi|dpi|beta"
    r"|duration|dso|dpo|dscr|ltv|wacc|cagr|bps|pct|percent(?:age)?|growth$"
    r"|ev ?/ ?[a-z]+|p ?/ ?e|debt ?/ ?ebitda)(?![a-z])",
    re.IGNORECASE,
)


_PART_OF_WHOLE_RE = re.compile(r"% of|(?:share|percent(?:age)?|pct) of|weight|allocation", re.IGNORECASE)


_EACH_RE = re.compile(
    r"(?<![a-z])(?:unit|share|strike|closing|entry|exit) prices?(?![a-z])|(?<![a-z])(?:prices? )?per (?:share|unit)",
    re.IGNORECASE,
)


_BASIS_POINTS_RE = re.compile(r"(?i:(?<![a-z])bps(?![a-z])|\(bp\))|(?<![A-Za-z])bp(?![A-Za-z])")


_OWED_RE = re.compile(
    r"(?<![a-z])(?:amounts?|balances?|payments?|principal|interest|fees?|tax(?:es)?) due(?![a-z])",
    re.IGNORECASE,
)


_AMOUNT_NAME_RE = re.compile(
    r"run[ -]?rate|margin (?:loan|call|debt|balance)|[$€£¥]|(?<![a-z])(?:notional|revenues?|amounts?|expenses?|costs?|income|profit|balance)(?![a-z])",
    re.IGNORECASE,
)


def adds_up(header: str, values: list[float], *, money: bool = False) -> bool:
    """Whether the sum of a column says anything: not that of years, ranks, multiples or rates. ``money``: its cells are
    shown as amounts."""
    name = re.sub(r"[\s_]+", " ", header).strip()
    if _NAMES_ROWS_RE.fullmatch(name):
        return False
    if (
        values
        and _YEAR_WORD_RE.search(_OWED_RE.sub("", name))
        and all(v == int(v) and 1900 <= v <= 2100 for v in values)
    ):
        return False
    if _EACH_RE.search(name) or _BASIS_POINTS_RE.search(name):
        return False
    if (
        money
        or _AMOUNT_NAME_RE.search(name)
        or _PART_OF_WHOLE_RE.search(name)
        or not _RATE_NAME_RE.search(name)
    ):
        return True
    return any(abs(v) > 100 for v in values)
