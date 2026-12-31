from __future__ import annotations

import html as html_mod
from typing import Any

from sandbox_mcp.pptx_builder.measures import _XML_CTRL_RE


def _clean(val: Any) -> str:
    return _XML_CTRL_RE.sub("", str(val if val is not None else ""))


def _esc_attr(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=True)


def _esc_text(val: Any) -> str:
    return html_mod.escape(_clean(val), quote=False)
