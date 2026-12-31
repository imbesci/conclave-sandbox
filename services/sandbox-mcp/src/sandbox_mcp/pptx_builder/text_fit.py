from __future__ import annotations

import math

from sandbox_mcp.pptx_builder.measures import _BOLD_SPAN_RE
from sandbox_mcp.pptx_builder.text_xml import _clean


def _estimate_wrapped_lines(
    text: str,
    box_w_emu: int,
    *,
    sz_hundredths: int,
    bold: bool = False,
) -> int:
    clean_t = _BOLD_SPAN_RE.sub(r"\1", _clean(text))
    if not clean_t:
        return 1
    w_pt = max(16.0, box_w_emu / 12_700.0)
    pt = max(6.0, sz_hundredths / 100.0)
    upper_ratio = sum(1 for c in clean_t if c.isupper()) / max(1, len(clean_t))
    char_w_factor = 0.59 if (bold and upper_ratio >= 0.55) else (0.56 if bold else 0.53)
    chars_per_line = max(6.0, w_pt / (pt * char_w_factor))
    total = 0
    for seg in clean_t.splitlines() or [""]:
        words = seg.split()
        if not words:
            total += 1
            continue
        cur = 0
        lines = 1
        for wd in words:
            wlen = len(wd)
            if cur == 0:
                if wlen > chars_per_line:
                    lines += math.ceil(wlen / chars_per_line) - 1
                    cur = wlen % max(1, int(chars_per_line))
                else:
                    cur = wlen
            elif cur + 1 + wlen <= chars_per_line:
                cur += 1 + wlen
            else:
                lines += 1
                if wlen > chars_per_line:
                    lines += math.ceil(wlen / chars_per_line) - 1
                    cur = wlen % max(1, int(chars_per_line))
                else:
                    cur = wlen
        total += lines
    return max(1, total)


def _estimate_text_block_h_emu(
    texts: list[str],
    box_w_emu: int,
    *,
    sz_hundredths: int,
    line_mult: float = 1.24,
    spc_aft_hundredths: int = 600,
    bold: bool = False,
) -> int:
    if not texts or box_w_emu <= 0:
        return 0
    pt = max(6.0, sz_hundredths / 100.0)
    spc_pt = max(0.0, spc_aft_hundredths / 100.0)
    total_lines = sum(
        _estimate_wrapped_lines(t, box_w_emu, sz_hundredths=sz_hundredths, bold=bold) for t in texts
    )
    est_pt = total_lines * pt * line_mult + max(0, len(texts) - 1) * spc_pt + pt * 0.25
    return round(est_pt * 12_700.0)


def _estimate_fit_font_sz(
    texts: list[str],
    box_w_emu: int,
    box_h_emu: int,
    *,
    base_sz: int,
    min_sz: int = 950,
    line_mult: float = 1.25,
    extra_para_pt: float = 7.0,
    bold: bool = False,
) -> int:
    """Step font size down gently when dense text would otherwise overflow a card or container."""
    if not texts or box_w_emu <= 0 or box_h_emu <= 0:
        return base_sz
    h_pt = box_h_emu / 12_700.0
    for sz in range(base_sz, min_sz - 1, -50):
        pt = sz / 100.0
        total_lines = sum(_estimate_wrapped_lines(t, box_w_emu, sz_hundredths=sz, bold=bold) for t in texts)
        est_h = total_lines * pt * line_mult + max(0, len(texts) - 1) * extra_para_pt
        if est_h <= h_pt * 0.94:
            return sz
    return min_sz
