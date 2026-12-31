from __future__ import annotations

import re

SLIDE_W = 12_192_000


SLIDE_H = 6_858_000


MARGIN_X = 640_000


CONTENT_W = SLIDE_W - 2 * MARGIN_X


HEADER_RULE_Y = 1_160_000


BODY_TOP = 1_300_000


BODY_BOT = 6_260_000


BODY_H = BODY_BOT - BODY_TOP


FOOTER_RULE_Y = 6_360_000


FOOTER_TEXT_Y = 6_410_000


_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]")


_NUMERIC_CELL_RE = re.compile(
    r"^\s*[\+\-\(]?[\$€£¥]?\s*\d[\d,\.]*\s*(?:%|x|X|bps|bp|mm|m|M|b|B|k|K|bn|tn)?\)?\s*$"
)


_BOLD_SPAN_RE = re.compile(r"\*\*([^*]+)\*\*")
