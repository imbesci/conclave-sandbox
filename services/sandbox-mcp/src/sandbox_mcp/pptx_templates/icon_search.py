from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_icons.catalog import ICON_CATALOG as _BUILTIN_ICON_CATALOG
from sandbox_mcp.pptx_icons.names import ICON_ALIASES as _BUILTIN_ICON_ALIASES
from sandbox_mcp.pptx_templates.icon_shapes import _icon_tokens, _slugify_icon
from sandbox_mcp.pptx_templates.layouts import HarvestedIcon


def match_harvested_icon(icons: list[HarvestedIcon], query: str) -> HarvestedIcon | None:
    """Match a requested icon name/label against a corporate slide pack's harvested accessible icons.

    Supports explicit `pack:<id>` / `corp:<id>` prefixes, exact ID/label matches, and high-precision
    accessibility alt-text/tag token overlap. Returns `None` when no corporate icon clearly fits so
    callers can gracefully fall back to the built-in offline vector icon set.
    """
    if not icons or not query:
        return None
    raw = str(query).strip()
    explicit_pack = False
    for pref in ("pack:", "corp:", "brand:", "template:"):
        if raw.lower().startswith(pref):
            raw = raw[len(pref) :].strip()
            explicit_pack = True
            break
    if not raw:
        return None
    low = raw.lower()
    slug_q = _slugify_icon(raw)

    for ic in icons:
        if ic.icon_id.lower() == low or ic.icon_id == slug_q:
            return ic
    for ic in icons:
        if ic.label.lower() == low:
            return ic

    is_builtin_query = (
        low in _BUILTIN_ICON_CATALOG
        or low in _BUILTIN_ICON_ALIASES
        or slug_q in _BUILTIN_ICON_CATALOG
        or slug_q in _BUILTIN_ICON_ALIASES
    )

    q_toks = _icon_tokens(raw)
    if not q_toks:
        return None

    best_ic: HarvestedIcon | None = None
    best_score = 0.0
    for ic in icons:
        if not explicit_pack and is_builtin_query and not ic.category:
            continue
        lbl_toks = set(_icon_tokens(ic.label))
        tag_toks = set(ic.tags)
        alt_toks = set(_icon_tokens(ic.alt_text))
        cat_toks = set(_icon_tokens(ic.category))

        hits = 0
        score = 0.0
        for qt in q_toks:
            if qt in lbl_toks or any(
                lt.startswith(qt) or (len(lt) >= 4 and qt.startswith(lt)) for lt in lbl_toks
            ):
                hits += 1
                score += 3.0
            elif qt in tag_toks or any(
                tt.startswith(qt) or (len(tt) >= 4 and qt.startswith(tt)) for tt in tag_toks
            ):
                hits += 1
                score += 2.0
            elif qt in alt_toks:
                hits += 1
                score += 1.5
            elif explicit_pack and qt in cat_toks:
                hits += 1
                score += 0.75
        if hits == 0:
            continue
        min_hits = (
            len(q_toks) if len(q_toks) <= 2 and not explicit_pack else max(1, (len(q_toks) * 3 + 4) // 5)
        )
        if hits < min_hits:
            continue
        if lbl_toks and len(lbl_toks) == len(q_toks):
            score += 0.5
        if score > best_score:
            best_score = score
            best_ic = ic

    return best_ic


def search_harvested_icons(
    icons: list[HarvestedIcon] | list[dict[str, Any]],
    query: str = "",
    *,
    limit: int = 40,
) -> list[dict[str, Any]]:
    """Search harvested corporate icons (dataclass or catalog dicts) by accessibility label/alt-text/category."""
    dicts = [
        ic.to_dict() if isinstance(ic, HarvestedIcon) else dict(ic)
        for ic in icons
        if isinstance(ic, (HarvestedIcon, dict))
    ]
    q = (query or "").strip()
    if not q:
        return dicts[:limit]
    q_low = q.lower()
    q_toks = _icon_tokens(q) or [q_low]
    scored: list[tuple[float, int, dict[str, Any]]] = []
    for idx, d in enumerate(dicts):
        lbl = str(d.get("label") or "").lower()
        iid = str(d.get("id") or "").lower()
        alt = str(d.get("alt_text") or "").lower()
        cat = str(d.get("category") or "").lower()
        tags = " ".join(str(t).lower() for t in (d.get("tags") or []))
        score = 0.0
        if q_low == iid or q_low == lbl:
            score += 10.0
        elif q_low in lbl or q_low in iid:
            score += 5.0
        for t in q_toks:
            if t in lbl or t in iid:
                score += 3.0
            elif t in tags:
                score += 2.0
            elif t in alt:
                score += 1.5
            elif t in cat:
                score += 1.0
        if score > 0:
            scored.append((-score, idx, d))
    scored.sort(key=lambda x: (x[0], x[1]))
    return [d for _, _, d in scored[:limit]]
