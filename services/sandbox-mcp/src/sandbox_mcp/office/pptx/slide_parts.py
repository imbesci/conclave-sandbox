from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.audit.content_types import _resolve_ooxml_rel_target
from sandbox_mcp.office.xml_basics import _parse_xml
from sandbox_mcp.office.xml_names import _NS_A, _NS_P, _NS_REL, _REL_NOTES_SLIDE
from sandbox_mcp.pptx_templates.layouts import LayoutSpec as _PptxLayoutSpec
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog as _PptxTemplateCatalog
from sandbox_mcp.pptx_templates.package_paths import _rel_path_for as _pptx_rel_path_for


def _pick_layout_for_section(
    cat: _PptxTemplateCatalog,
    norm: dict[str, Any],
    *,
    has_image: bool = False,
    warnings: list[str] | None = None,
) -> _PptxLayoutSpec | None:
    """Select the best corporate Slide Layout for a content section."""
    explicit = norm.get("layout")
    if isinstance(explicit, int) or (
        isinstance(explicit, str)
        and explicit.strip()
        and explicit.strip().lower() not in ("", "icon_grid", "process", "timeline")
    ):
        lay = cat.pick_layout(name_or_role=explicit, allow_fallback=False)
        if lay is not None:
            return lay
        if warnings is not None:
            warnings.append(f"template layout {explicit!r} not found; fell back to default layout")

    if cat.styling_mode == "slide_shapes":
        return cat.pick_layout(prefer_roles=("blank", "title_only", "content"))

    has_rich = bool(
        norm.get("metrics")
        or norm.get("chart")
        or norm.get("table")
        or norm.get("icon_items")
        or norm.get("steps")
        or norm.get("callout")
        or has_image
    )
    cols = norm.get("columns") or []
    has_col_icons = any(isinstance(c, dict) and c.get("icon") for c in cols)
    if (not has_rich) and len(cols) == 2 and (not has_col_icons) and not norm.get("subtitle"):
        return cat.pick_layout(prefer_roles=("two_column", "content", "title_only", "blank"))
    if (
        (not has_rich)
        and (not cols)
        and bool(norm.get("bullets") or norm.get("text"))
        and not norm.get("subtitle")
    ):
        return cat.pick_layout(prefer_roles=("content", "title_only", "blank"))
    return cat.pick_layout(prefer_roles=("title_only", "content", "blank"))


def _insert_into_sp_tree(sp_tree: LET._Element, el: LET._Element) -> None:
    """Insert a shape/pic into `<p:spTree>` before any trailing `<p:extLst>` (OOXML schema order)."""
    ext_lst = sp_tree.find(f"{{{_NS_P}}}extLst")
    if ext_lst is not None:
        sp_tree.insert(sp_tree.index(ext_lst), el)
    else:
        sp_tree.append(el)


def _safe_emu(
    val: Any,
    default_in: float,
    *,
    min_emu: int,
    max_emu: int,
    name: str,
) -> int:
    import math

    if val is None:
        n = float(default_in)
    elif isinstance(val, bool):
        raise ValueError(f"{name} must be a finite number")
    else:
        try:
            n = float(val)
        except (TypeError, ValueError, OverflowError) as exc:
            raise ValueError(f"{name} must be a finite number") from exc
    if not math.isfinite(n):
        raise ValueError(f"{name} must be a finite number")
    lo_in = min_emu / 914_400.0
    hi_in = max_emu / 914_400.0
    clamped = max(lo_in, min(hi_in, n))
    return max(min_emu, min(max_emu, int(clamped * 914_400)))


def _read_slide_notes_text(parts: dict[str, bytes], slide_part: str) -> str:
    """Read existing speaker notes text from `slide_part` if linked."""
    s_rels_path = _pptx_rel_path_for(slide_part)
    if s_rels_path not in parts:
        return ""
    try:
        for rel in _parse_xml(parts[s_rels_path]).findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == _REL_NOTES_SLIDE and rel.get("Target"):
                npart = _resolve_ooxml_rel_target(slide_part, rel.get("Target", ""))
                if npart and npart in parts:
                    nroot = _parse_xml(parts[npart])
                    lines = []
                    for p_el in nroot.findall(f".//{{{_NS_A}}}p"):
                        txt = "".join(t.text or "" for t in p_el.findall(f".//{{{_NS_A}}}t")).strip()
                        if txt and not txt.isdigit():
                            lines.append(txt)
                    return "\n".join(lines)
    except Exception:
        return ""
    return ""
