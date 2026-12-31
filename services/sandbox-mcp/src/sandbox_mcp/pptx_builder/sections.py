from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_templates.colors import normalize_hex


def _build_section(
    raw: dict[str, Any],
    heading,
    subtitle,
    kicker,
    layout_val: str | int,
    layout_low,
    text,
    notes,
    bullets: list[str],
) -> dict[str, Any]:
    metrics: list[dict[str, Any]] = []
    raw_metrics = raw.get("metrics") or raw.get("kpis") or raw.get("stats")
    if isinstance(raw_metrics, list):
        metrics = [
            m for m in raw_metrics if isinstance(m, dict) and (m.get("value") is not None or m.get("label"))
        ]

    columns: list[dict[str, Any]] = []
    raw_cols = raw.get("columns") or raw.get("panels")
    if isinstance(raw_cols, list):
        columns = [c for c in raw_cols if isinstance(c, dict)]

    icon_items: list[dict[str, Any]] = []
    raw_items = raw.get("icon_items") if raw.get("icon_items") is not None else raw.get("items")
    if isinstance(raw_items, list) and raw_items:
        if all(isinstance(x, str) for x in raw_items) and not bullets:
            bullets = [x.strip() for x in raw_items if x.strip()]
        elif all(isinstance(x, dict) for x in raw_items):
            if layout_low in ("icon_grid", "icons", "pillars", "features", "capabilities") or any(
                x.get("icon") for x in raw_items
            ):
                icon_items = raw_items
            elif not columns:
                columns = raw_items

    steps: list[dict[str, Any]] = []
    raw_steps = raw.get("steps") or raw.get("timeline") or raw.get("milestones")
    if isinstance(raw_steps, list):
        steps = [s for s in raw_steps if isinstance(s, dict)]

    raw_cards = raw.get("cards")
    if isinstance(raw_cards, list) and raw_cards:
        if all(isinstance(c, dict) and c.get("value") is not None for c in raw_cards):
            metrics = metrics or raw_cards
        elif all(isinstance(c, dict) and c.get("icon") for c in raw_cards) and len(raw_cards) >= 4:
            icon_items = icon_items or raw_cards
        elif all(isinstance(c, dict) for c in raw_cards):
            columns = columns or raw_cards

    raw_content = raw.get("content")
    if raw_content is not None and not (bullets or text or metrics or columns or icon_items or steps):
        if isinstance(raw_content, str) and raw_content.strip():
            text = raw_content.strip()
        elif isinstance(raw_content, list) and raw_content:
            if all(isinstance(x, str) for x in raw_content):
                bullets = [x.strip() for x in raw_content if x.strip()]
            elif all(isinstance(x, dict) and x.get("value") is not None for x in raw_content):
                metrics = raw_content
            elif all(isinstance(x, dict) for x in raw_content):
                columns = raw_content

    table = raw.get("table") if isinstance(raw.get("table"), dict) else None
    chart = raw.get("chart") if isinstance(raw.get("chart"), dict) else None
    callout = raw.get("callout")
    image = raw.get("image") if isinstance(raw.get("image"), dict) else None
    clone_slide = (
        raw.get("clone_slide")
        if isinstance(raw.get("clone_slide"), int) and not isinstance(raw.get("clone_slide"), bool)
        else None
    )

    return {
        "heading": heading or ("Section" if layout_low == "section" else "Key Highlights"),
        "subtitle": subtitle,
        "kicker": kicker,
        "layout": layout_val,
        "layout_low": layout_low,
        "text": text,
        "bullets": bullets,
        "metrics": metrics,
        "columns": columns,
        "icon_items": icon_items,
        "steps": steps,
        "table": table,
        "chart": chart,
        "callout": callout,
        "image": image,
        "clone_slide": clone_slide,
        "replacements": raw.get("replacements"),
        "shape_updates": raw.get("shape_updates"),
        "table_updates": raw.get("table_updates"),
        "notes": notes,
        "override_bg": normalize_hex(raw.get("override_bg") or raw.get("background")),
    }


def _normalize_section(raw: dict[str, Any]) -> dict[str, Any]:
    """Forgivingly normalize common LLM section schemas including corporate icons, timelines, layouts & clones."""
    if not isinstance(raw, dict):
        return {
            "heading": "Overview",
            "subtitle": "",
            "kicker": "",
            "layout": "",
            "layout_low": "",
            "override_bg": None,
            "text": "",
            "bullets": [str(raw)],
            "metrics": [],
            "columns": [],
            "icon_items": [],
            "steps": [],
            "table": None,
            "chart": None,
            "callout": None,
            "image": None,
            "clone_slide": None,
            "replacements": None,
            "shape_updates": None,
            "table_updates": None,
            "notes": None,
        }

    heading = str(
        raw.get("heading") or raw.get("title") or raw.get("slide_title") or raw.get("name") or ""
    ).strip()
    subtitle = str(raw.get("subtitle") or raw.get("takeaway") or raw.get("subhead") or "").strip()
    kicker = str(
        raw.get("kicker") or raw.get("category") or raw.get("eyebrow") or raw.get("tag") or ""
    ).strip()
    raw_layout = raw.get("layout") if raw.get("layout") is not None else raw.get("layout_name")
    if raw_layout is None and raw.get("layout_index") is not None:
        raw_layout = raw.get("layout_index")
    layout_val: str | int = raw_layout if isinstance(raw_layout, int) else str(raw_layout or "").strip()
    layout_low = str(layout_val).lower()
    text = str(raw.get("text") or raw.get("body") or raw.get("summary") or raw.get("paragraph") or "").strip()
    notes = str(raw.get("notes") or raw.get("speaker_notes") or "").strip() or None

    raw_bullets = raw.get("bullets") or raw.get("points") or raw.get("highlights")
    bullets: list[str] = []
    if isinstance(raw_bullets, list):
        bullets = [str(b).strip() for b in raw_bullets if str(b).strip()]
    elif isinstance(raw_bullets, str) and raw_bullets.strip():
        bullets = [ln.lstrip("•-* ").strip() for ln in raw_bullets.splitlines() if ln.strip()]

    return _build_section(raw, heading, subtitle, kicker, layout_val, layout_low, text, notes, bullets)
