from __future__ import annotations

from sandbox_mcp.pptx_builder.colors import _color_xml
from sandbox_mcp.pptx_builder.measures import _BOLD_SPAN_RE
from sandbox_mcp.pptx_builder.text_xml import _clean, _esc_attr, _esc_text
from sandbox_mcp.pptx_builder.themes import DeckTheme


def _runs_xml(
    text: str,
    *,
    sz: int,
    color: str,
    bold: bool = False,
    bold_color: str | None = None,
    font: str = "Calibri",
    parse_bold: bool = True,
    scheme_slot: str | None = None,
    bold_scheme_slot: str | None = None,
    theme: DeckTheme | None = None,
) -> str:
    """Build DrawingML `<a:r>` elements, converting `**lead-in**` spans into bold runs."""
    raw = _clean(text)
    f_esc = _esc_attr(font or "Calibri")
    if not raw:
        return (
            f'<a:endParaRPr lang="en-US" sz="{sz}">'
            f"<a:solidFill>{_color_xml(color, scheme_slot=scheme_slot, theme=theme)}</a:solidFill>"
            f'<a:latin typeface="{f_esc}"/></a:endParaRPr>'
        )

    def _run(chunk: str, is_b: bool, clr: str, slot: str | None) -> str:
        b_attr = ' b="1"' if is_b else ""
        return (
            "<a:r>"
            f'<a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f"<a:solidFill>{_color_xml(clr, scheme_slot=slot, theme=theme)}</a:solidFill>"
            f'<a:latin typeface="{f_esc}"/><a:cs typeface="{f_esc}"/>'
            "</a:rPr>"
            f"<a:t>{_esc_text(chunk)}</a:t>"
            "</a:r>"
        )

    if not parse_bold or "**" not in raw:
        if parse_bold and not bold and bold_color and ": " in raw:
            head, rest = raw.split(": ", 1)
            if 2 <= len(head) <= 44 and not head.startswith(("http", "www")):
                return _run(head + ": ", True, bold_color, bold_scheme_slot) + _run(
                    rest, False, color, scheme_slot
                )
        return _run(raw, bold, color, scheme_slot)

    parts: list[str] = []
    pos = 0
    for m in _BOLD_SPAN_RE.finditer(raw):
        if m.start() > pos:
            parts.append(_run(raw[pos : m.start()], bold, color, scheme_slot))
        parts.append(_run(m.group(1), True, bold_color or color, bold_scheme_slot or scheme_slot))
        pos = m.end()
    if pos < len(raw):
        parts.append(_run(raw[pos:], bold, color, scheme_slot))
    return "".join(parts)
