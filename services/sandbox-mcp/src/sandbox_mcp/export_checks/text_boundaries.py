from __future__ import annotations

import html
import re

_PADDED_HEX_CHARREF_RE = re.compile(r"&#([xX])0+([0-9A-Fa-f]{1,7})(;?)")


_PADDED_DEC_CHARREF_RE = re.compile(r"&#0+([0-9]{1,7})(;?)")


_LONG_CHARREF_RE = re.compile(r"&#(?:[xX]0*[1-9A-Fa-f][0-9A-Fa-f]{7,}|0*[1-9][0-9]{7,});?")


_TRAILING_PADDED_CHARREF_RE = re.compile(r"^&#([xX]?)0+([0-9A-Fa-f]{0,16})$")


_TRAILING_PARTIAL_ENTITY_RE = re.compile(
    r"^&(?:#(?:[xX][0-9A-Fa-f]{0,16}|[0-9]{0,16})?|[A-Za-z][A-Za-z0-9]{0,31})?$"
)


_CDATA_DELIM_RE = re.compile(r"<!\[CDATA\[|\]\]>")


_BOUNDARY_PREFIXES = ("<![CDATA[", "<!--", "-->", "]]>", "<?", "?>")


def _safe_html_unescape(text: str) -> str:
    """L-4 + M-2: Normalize zero-padded numeric charrefs (`&#x0000000041;` -> `&#x41;`, `&#000000065;` -> `&#65;`)
    so credentials encoded with leading zeros are ALWAYS decoded & caught, while dropping truly out-of-range
    (>= 8 significant digits, > 0x10FFFF) charrefs before `html.unescape` to prevent 4300-digit `ValueError`."""
    if "&" not in text:
        return text
    if "&#" in text:
        text = _LONG_CHARREF_RE.sub("", text)
        text = _PADDED_HEX_CHARREF_RE.sub(r"&#\1\2\3", text)
        text = _PADDED_DEC_CHARREF_RE.sub(r"&#\1\2", text)
    try:
        return html.unescape(text)
    except ValueError:
        return text


def _split_entity_carry(text: str) -> tuple[str, str]:
    """L-2: Hold back any trailing incomplete HTML entity or arbitrarily zero-padded numeric charref (`&#000...065`)
    in O(1) memory (collapsing excessive leading zeros to a single `0`) so chunk boundaries never split a charref!"""
    if not text or "&" not in text:
        return text, ""
    amp = text.rfind("&")
    if amp == -1:
        return text, ""
    tail = text[amp:]
    if ";" in tail or "<" in tail or ">" in tail or " " in tail or "\n" in tail:
        return text, ""
    if tail.startswith("&#"):
        mp = _TRAILING_PADDED_CHARREF_RE.match(tail)
        if mp is not None:
            return text[:amp], f"&#{mp.group(1)}0{mp.group(2)}"
    if len(tail) <= 33 and _TRAILING_PARTIAL_ENTITY_RE.match(tail) is not None:
        return text[:amp], tail
    return text, ""


def _split_boundary_carry(text: str) -> tuple[str, str]:
    """M-3 + L-2: Hold back trailing partial markup tokens (`<`, `<!--`, `-->`, `<![CDATA[`, `]]>`, `<?`, `?>`)
    OR incomplete entities/zero-padded charrefs so 256 KB chunk boundaries never split tokens or charrefs!"""
    n = len(text)
    if n == 0:
        return "", ""
    max_hold = min(8, n)
    for k in range(max_hold, 0, -1):
        suf = text[n - k :]
        for tok in _BOUNDARY_PREFIXES:
            if k < len(tok) and tok.startswith(suf):
                return text[: n - k], suf
    if text.endswith("<"):
        return text[:-1], "<"
    return _split_entity_carry(text)
