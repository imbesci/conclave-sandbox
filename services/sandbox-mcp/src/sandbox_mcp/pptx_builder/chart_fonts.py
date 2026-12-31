from __future__ import annotations

import atexit
import hashlib
import os
import shutil
import tempfile
from typing import Any

from sandbox_mcp.pptx_templates.fonts import validate_font_bytes

_BRAND_FONT_DIR: str | None = None


_BRAND_FONT_FAMILIES: dict[str, str] = {}


def _register_brand_fonts(custom_fonts: list[tuple[str, bytes]] | None, fm: Any) -> list[str]:
    """Register validated TTF/OTF brand fonts once per process in a persistent temp dir so matplotlib never
    hits missing files or rebuilds its font cache between charts (M7)."""
    global _BRAND_FONT_DIR
    if not custom_fonts:
        return []
    font_chain: list[str] = []
    if _BRAND_FONT_DIR is None or not os.path.isdir(_BRAND_FONT_DIR):
        _BRAND_FONT_DIR = tempfile.mkdtemp(prefix="conclave-brand-fonts-")
        atexit.register(shutil.rmtree, _BRAND_FONT_DIR, True)
    for _fname, fbytes in custom_fonts[:4]:
        if not isinstance(fbytes, (bytes, bytearray)) or not fbytes:
            continue
        raw = bytes(fbytes)
        digest = hashlib.sha256(raw).hexdigest()[:24]
        cached = _BRAND_FONT_FAMILIES.get(digest)
        if cached is not None:
            if cached and cached not in font_chain:
                font_chain.append(cached)
            continue
        try:
            ext = validate_font_bytes(raw)
            fp = os.path.join(_BRAND_FONT_DIR, f"brand_{digest}{ext}")
            if not os.path.exists(fp):
                with open(fp, "wb") as fh:
                    fh.write(raw)
            fm.fontManager.addfont(fp)
            fam = fm.FontProperties(fname=fp).get_name() or ""
            _BRAND_FONT_FAMILIES[digest] = fam
            if fam and fam not in font_chain:
                font_chain.append(fam)
        except Exception:
            _BRAND_FONT_FAMILIES[digest] = ""
    return font_chain
