from __future__ import annotations

from dataclasses import replace
from typing import Any

from sandbox_mcp.pptx_builder.theme_colors import _safe_logo_width, _synthesize_theme_from_colors
from sandbox_mcp.pptx_builder.themes import _PRESET_ALIASES, THEMES, DeckTheme, _clean_font_name
from sandbox_mcp.pptx_templates.colors import contrast_ratio, is_dark_color, normalize_hex
from sandbox_mcp.pptx_templates.layouts import TemplateCatalog


def theme_from_template_catalog(cat: TemplateCatalog) -> DeckTheme:
    """Derive a WCAG-safe `DeckTheme` directly from an inspected corporate PowerPoint template."""
    preset_key = (cat.theme_name or "").strip().lower()
    if preset_key in THEMES:
        p = THEMES[preset_key]
        cat_bg = cat.master_bg_hex or cat.resolve_scheme_hex("bg1")
        cat_acc = cat.clr_scheme.get("accent1")
        if (
            (cat_acc is None or cat_acc == p.accent)
            and (cat_bg is None or cat_bg == p.bg)
            and cat.major_font == p.heading_font
            and cat.minor_font == p.body_font
        ):
            return replace(p, slide_w=cat.slide_w, slide_h=cat.slide_h)

    if cat.styling_mode == "slide_shapes" and (cat.detected_slide_palette or cat.detected_text_hex):
        bg = cat.detected_slide_bg or cat.master_bg_hex or cat.resolve_scheme_hex("bg1") or "FFFFFF"
        surf = cat.detected_surface_hex
        pal = [
            c
            for c in cat.detected_slide_palette
            if c != bg
            and c != surf
            and contrast_ratio(c, bg) >= 2.0
            and (surf is None or contrast_ratio(c, surf) >= 2.0)
        ]
        primary = cat.detected_text_hex or (pal[0] if pal else "0F172A")
        accent = next((c for c in pal if c != primary), primary)
        clean_fonts = [
            f
            for f in cat.detected_fonts
            if not any(tag in f.lower() for tag in (" black", " heavy", " ultra", " extrabold"))
        ]
        h_font = (
            clean_fonts[0]
            if clean_fonts
            else (cat.detected_fonts[0] if cat.detected_fonts else cat.major_font)
        )
        b_font = clean_fonts[0] if clean_fonts else h_font
        ov_shape: dict[str, Any] = {}
        if surf:
            ov_shape["surface"] = surf
        if cat.detected_text_hex:
            ov_shape["title"] = cat.detected_text_hex
            ov_shape["text"] = cat.detected_text_hex
        seed_order = [c for c in [accent, primary, *pal] if c]
        return _synthesize_theme_from_colors(
            name=cat.theme_name or "TemplateBrand",
            primary=primary,
            accent=accent,
            bg=bg,
            heading_font=h_font,
            body_font=b_font,
            chart_palette=tuple(dict.fromkeys(seed_order)) if seed_order else None,
            overrides=ov_shape,
            use_scheme_clr=False,
            slide_w=cat.slide_w,
            slide_h=cat.slide_h,
        )

    bg = cat.master_bg_hex or cat.resolve_scheme_hex("bg1") or "FFFFFF"
    dark_bg = is_dark_color(bg)
    tx1 = cat.resolve_scheme_hex("tx1") or ("F8FAFC" if dark_bg else "0F172A")
    tx2 = cat.resolve_scheme_hex("tx2") or cat.clr_scheme.get("dk2") or tx1
    bg2 = cat.resolve_scheme_hex("bg2")
    accents = [
        cat.clr_scheme[k]
        for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
        if k in cat.clr_scheme
    ]
    accent = accents[0] if accents else "2563EB"
    if dark_bg:
        primary = bg2 if (bg2 and is_dark_color(bg2)) else bg
    else:
        primary = tx2 if (tx2 and contrast_ratio(tx2, bg) >= 2.5) else tx1
    cover_layout = cat.pick_layout(prefer_roles=("cover",))
    cover_bg = cover_layout.bg_hex if (cover_layout and cover_layout.bg_hex) else None
    ov: dict[str, Any] = {
        "title": tx1,
        "text": tx2 if (dark_bg and tx2 and contrast_ratio(tx2, bg) >= 4.5) else tx1,
    }
    if bg2 and bg2 != bg and is_dark_color(bg2) == dark_bg:
        ov["surface"] = bg2
    if cover_bg:
        ov["cover_bg"] = cover_bg
    has_tpl_placeholders = any(l.placeholders for l in cat.layouts)
    return _synthesize_theme_from_colors(
        name=cat.theme_name or "CorporateTemplate",
        primary=primary,
        accent=accent,
        bg=bg,
        heading_font=cat.major_font,
        body_font=cat.minor_font,
        chart_palette=tuple(accents[:6]) if accents else None,
        overrides=ov,
        use_scheme_clr=has_tpl_placeholders,
        slide_w=cat.slide_w,
        slide_h=cat.slide_h,
    )


def _build_overridden_theme(explicit_dict: dict[str, Any], base, has_color_ov) -> DeckTheme:
    h_font = _clean_font_name(
        explicit_dict.get("heading_font") or explicit_dict.get("major_font") or explicit_dict.get("font"),
        base.heading_font,
    )
    b_font = _clean_font_name(
        explicit_dict.get("body_font") or explicit_dict.get("minor_font") or explicit_dict.get("font"),
        base.body_font,
    )
    m_font = _clean_font_name(explicit_dict.get("mono_font"), base.mono_font)

    use_scheme = (
        bool(explicit_dict["use_theme_colors"])
        if "use_theme_colors" in explicit_dict
        else (base.use_scheme_clr and not has_color_ov)
    )

    if not has_color_ov:
        return replace(
            base,
            heading_font=h_font,
            body_font=b_font,
            mono_font=m_font,
            brand_name=str(
                explicit_dict.get("brand_name") or explicit_dict.get("name") or base.brand_name
            ).strip()[:80],
            footer_text=str(
                explicit_dict.get("footer_text")
                or explicit_dict.get("confidentiality")
                or explicit_dict.get("disclaimer")
                or base.footer_text
            ).strip()[:140],
            use_scheme_clr=use_scheme,
            logo_position=str(explicit_dict.get("logo_position") or base.logo_position).strip().lower(),
            logo_width_in=_safe_logo_width(explicit_dict.get("logo_width_in"), base.logo_width_in),
        )

    primary = (
        normalize_hex(explicit_dict.get("primary"))
        or normalize_hex(explicit_dict.get("table_hdr_bg"))
        or base.table_hdr_bg
    )
    accent = (
        normalize_hex(explicit_dict.get("accent"))
        or normalize_hex(explicit_dict.get("secondary"))
        or base.accent
    )
    bg = normalize_hex(explicit_dict.get("bg") or explicit_dict.get("background")) or (
        None if ("is_dark" in explicit_dict or "dark" in explicit_dict) else base.bg
    )
    is_dark_flag: bool | None = None
    if "is_dark" in explicit_dict:
        is_dark_flag = bool(explicit_dict["is_dark"])
    elif "dark" in explicit_dict:
        is_dark_flag = bool(explicit_dict["dark"])
    elif bg is None:
        is_dark_flag = base.is_dark

    return _synthesize_theme_from_colors(
        name=str(explicit_dict.get("name") or explicit_dict.get("brand_name") or "custom").strip()[:48]
        or "custom",
        primary=primary,
        accent=accent,
        bg=bg,
        is_dark=is_dark_flag,
        heading_font=h_font,
        body_font=b_font,
        mono_font=m_font,
        chart_palette=None,
        overrides=explicit_dict,
        use_scheme_clr=use_scheme,
        slide_w=base.slide_w,
        slide_h=base.slide_h,
    )


def _apply_theme_overrides(explicit_dict: dict[str, Any], base) -> DeckTheme:
    if not explicit_dict:
        return base

    color_keys = {
        "primary",
        "secondary",
        "accent",
        "bg",
        "background",
        "surface",
        "border",
        "title",
        "text",
        "muted",
        "footer",
        "cover_bg",
        "cover_panel",
        "cover_sub",
        "cover_meta",
        "table_hdr_bg",
        "table_hdr_fg",
        "table_zebra",
        "table_total_bg",
        "positive",
        "negative",
        "warning",
        "chart_palette",
        "is_dark",
        "dark",
    }
    has_color_ov = any(k in explicit_dict for k in color_keys)

    return _build_overridden_theme(explicit_dict, base, has_color_ov)


def resolve_theme(
    name: str | dict[str, Any] | None,
    *,
    brand: dict[str, Any] | None = None,
    template_catalog: TemplateCatalog | None = None,
    saved_theme: DeckTheme | None = None,
) -> DeckTheme:
    """Resolve a built-in preset name, custom Brand Kit dict, and/or corporate template into a `DeckTheme`."""
    explicit_dict: dict[str, Any] = {}
    preset_name: str | None = None
    if isinstance(name, dict):
        explicit_dict.update(name)
        if isinstance(name.get("base"), str):
            preset_name = name["base"]
        elif isinstance(name.get("preset"), str):
            preset_name = name["preset"]
    elif isinstance(name, str) and name.strip():
        preset_name = name.strip()

    if isinstance(brand, dict):
        if isinstance(brand.get("colors"), dict):
            explicit_dict.update(brand["colors"])
        for k, v in brand.items():
            if k != "colors" and v is not None:
                explicit_dict[k] = v
        if isinstance(brand.get("base"), str) and not preset_name:
            preset_name = brand["base"]
        if isinstance(brand.get("preset"), str) and not preset_name:
            preset_name = brand["preset"]

    if isinstance(explicit_dict.get("colors"), dict):
        nested = explicit_dict.pop("colors")
        explicit_dict = {**nested, **explicit_dict}

    if saved_theme is not None and (not preset_name or preset_name.lower() in ("auto", "template")):
        base = saved_theme
        if template_catalog is not None:
            base = replace(base, slide_w=template_catalog.slide_w, slide_h=template_catalog.slide_h)
    elif template_catalog is not None and (
        not preset_name or preset_name.lower() in ("auto", "template", "institutional")
    ):
        base = theme_from_template_catalog(template_catalog)
    else:
        key = _PRESET_ALIASES.get((preset_name or "institutional").strip().lower(), "institutional")
        base = THEMES[key]
        if template_catalog is not None:
            base = replace(base, slide_w=template_catalog.slide_w, slide_h=template_catalog.slide_h)

    return _apply_theme_overrides(explicit_dict, base)
