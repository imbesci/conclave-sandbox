from __future__ import annotations

import io
import zipfile

from lxml import etree as LET
from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.pptx_builder.theme_choice import resolve_theme
from sandbox_mcp.pptx_builder.themes import THEMES
from sandbox_mcp.pptx_icons.catalog import ICON_CATALOG
from sandbox_mcp.pptx_icons.names import list_icons, resolve_icon_name
from sandbox_mcp.pptx_icons.rendering import render_icon_shapes
from sandbox_mcp.pptx_templates.colors import contrast_ratio

from tests.office.corporate_decks.helpers import _NS_A, _make_jpeg, _make_png, _prov


def test_offline_vector_icon_library_and_aliases():
    assert len(ICON_CATALOG) >= 75
    grouped = list_icons()
    assert {"finance", "strategy", "people", "governance", "tech", "ops", "esg", "arrows"}.issubset(
        grouped.keys()
    )
    assert resolve_icon_name("revenue") == "dollar"
    assert resolve_icon_name("growth") == "trending_up"
    assert resolve_icon_name("compliance") == "shield_check"
    assert resolve_icon_name("risk") == "alert_triangle"
    assert resolve_icon_name("revenue_growth") == "dollar"
    assert resolve_icon_name("totally_nonexistent_xyzzy") is None

    class _Seq:
        def __init__(self) -> None:
            self.n = 2

        def next(self) -> int:
            v = self.n
            self.n += 1
            return v

    wrap = (
        '<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    )
    for icon_name in ICON_CATALOG:
        shapes = render_icon_shapes(
            _Seq(), icon_name, 100_000, 100_000, 420_000, color="scheme:accent1", badge_fill="EFF6FF"
        )
        assert shapes
        root = LET.fromstring((wrap + "".join(shapes) + "</root>").encode())
        assert root.findall(f".//{{{_NS_A}}}schemeClr[@val='accent1']")


def test_custom_brand_kit_wcag_contrast_presets_and_dynamic_theme_xml():
    prov = _prov()
    for preset in THEMES:
        data, meta = create_pptx(
            title=f"Deck {preset}",
            sections=[{"heading": "Summary", "bullets": ["Item 1", "Item 2"]}],
            provenance=prov,
            theme=preset,
        )
        assert meta["theme_applied"] == preset
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            txml = zf.read("ppt/theme/theme1.xml").decode()
            assert THEMES[preset].accent in txml

    bad_brand = resolve_theme(
        {"bg": "#0A0A0A", "text": "#121212", "title": "#141414", "primary": "#003A70", "accent": "#C8102E"}
    )
    assert contrast_ratio(bad_brand.text, bad_brand.bg) >= 4.5
    assert contrast_ratio(bad_brand.title, bad_brand.bg) >= 4.5
    assert contrast_ratio(bad_brand.table_hdr_fg, bad_brand.table_hdr_bg) >= 4.5

    logo_light = _make_png(160, 48, (0, 58, 112))
    logo_dark = _make_png(160, 48, (255, 255, 255))
    slide_photo = _make_jpeg(320, 200, (12, 120, 100))

    sections = [
        {
            "heading": "Part 1: Executive Overview",
            "layout": "section",
            "subtitle": "Q4 Corporate Performance",
        },
        {
            "heading": "Key Performance Indicators",
            "kicker": "FINANCIALS",
            "metrics": [
                {"label": "Revenue", "value": "$412M", "delta": "+18% YoY", "icon": "revenue"},
                {"label": "EBITDA Margin", "value": "28.4%", "delta": "+210 bps", "icon": "margin"},
                {"label": "Risk Score", "value": "Low", "tone": "positive", "icon": "compliance"},
            ],
            "chart": {
                "type": "bar",
                "title": "Quarterly Revenue ($M)",
                "labels": ["Q1", "Q2", "Q3", "Q4"],
                "series": [{"name": "FY26", "values": [88, 96, 108, 120]}],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "bullets": ["**Expansion:** Enterprise ARR grew 24% across EMEA and North America."],
            "callout": {
                "title": "Board Takeaway",
                "text": "Ahead of plan on both revenue and margin.",
                "tone": "positive",
            },
        },
        {
            "heading": "Core Strategic Pillars",
            "layout": "icon_grid",
            "icon_items": [
                {"icon": "globe", "heading": "Global Expansion", "text": "Launch DACH & Nordics offices."},
                {"icon": "cpu", "heading": "AI Automation", "text": "Cut underwriting cycle time 40%."},
                {"icon": "shield_check", "heading": "Enterprise Trust", "text": "SOC2 Type II + ISO 27001."},
                {"icon": "leaf", "heading": "ESG Alignment", "text": "Net-zero cloud footprint by 2028."},
            ],
        },
        {
            "heading": "Execution Roadmap",
            "layout": "process",
            "steps": [
                {
                    "date": "Q1 2027",
                    "icon": "search",
                    "heading": "Discovery",
                    "text": "Audit legacy systems.",
                },
                {
                    "date": "Q2 2027",
                    "icon": "wrench",
                    "heading": "Build",
                    "text": "Ship corporate brand engine.",
                },
                {
                    "date": "Q3 2027",
                    "icon": "rocket",
                    "heading": "Rollout",
                    "text": "Deploy across all divisions.",
                },
            ],
        },
        {
            "heading": "Product Preview",
            "image": {"caption": "Live portfolio dashboard", "position": "right", "fit": "cover"},
            "bullets": ["**Real-time telemetry:** Sub-second updates.", "**Zero drift:** Unified schema."],
        },
    ]
    brand = {
        "brand_name": "Acme Capital Partners",
        "primary": "#003A70",
        "accent": "#C8102E",
        "heading_font": "Georgia",
        "body_font": "Arial",
        "footer_text": "CONFIDENTIAL — ACME CAPITAL PARTNERS",
        "logo_position": "top_right",
        "logo_width_in": 1.4,
    }
    b1, m1 = create_pptx(
        title="FY26 Board Review",
        subtitle="Annual Strategy & Capital Allocation",
        sections=sections,
        provenance=prov,
        brand=brand,
        logo_bytes=logo_light,
        logo_dark_bytes=logo_dark,
        slide_images={4: slide_photo},
    )
    b2, _ = create_pptx(
        title="FY26 Board Review",
        subtitle="Annual Strategy & Capital Allocation",
        sections=sections,
        provenance=prov,
        brand=brand,
        logo_bytes=logo_light,
        logo_dark_bytes=logo_dark,
        slide_images={4: slide_photo},
    )
    assert b1 == b2, "Branded PPTX with logos, charts, icons, and images must be byte-deterministic"
    assert m1["slide_count"] == 6
    verify_office_output_invariants(b1, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(b1)) as zf:
        names = set(zf.namelist())
        logo_files = [n for n in names if n.startswith("ppt/media/brand_logo")]
        assert len(logo_files) == 2
        txml = zf.read("ppt/theme/theme1.xml").decode()
        assert 'typeface="Georgia"' in txml and 'typeface="Arial"' in txml
        assert "C8102E" in txml
        s3 = zf.read("ppt/slides/slide3.xml").decode()
        assert "CONFIDENTIAL — ACME CAPITAL PARTNERS" in s3
        assert "<a:custGeom>" in s3
        s6 = zf.read("ppt/slides/slide6.xml").decode()
        assert "<a:srcRect " in s6
