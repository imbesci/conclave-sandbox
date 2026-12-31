from __future__ import annotations

import posixpath
from dataclasses import dataclass, field
from typing import Any


@dataclass(frozen=True)
class PlaceholderSpec:
    ph_type: str
    idx: str | None
    name: str
    x: int
    y: int
    cx: int
    cy: int

    def to_dict(self) -> dict[str, Any]:
        d: dict[str, Any] = {"type": self.ph_type, "name": self.name}
        if self.idx is not None:
            d["idx"] = self.idx
        if self.cx > 0 and self.cy > 0:
            d["bounds"] = {"x": self.x, "y": self.y, "cx": self.cx, "cy": self.cy}
        return d


@dataclass(frozen=True)
class LayoutSpec:
    index: int
    name: str
    layout_type: str
    role: str
    part: str
    master_part: str
    bg_hex: str | None
    placeholders: tuple[PlaceholderSpec, ...]
    content_box: tuple[int, int, int, int]
    clr_scheme: dict[str, str] = field(default_factory=dict)
    clr_map: dict[str, str] = field(default_factory=dict)
    major_font: str = "Calibri"
    minor_font: str = "Calibri"
    master_pic_boxes: tuple[tuple[int, int, int, int], ...] = ()
    master_footer_boxes: tuple[tuple[int, int, int, int], ...] = ()

    def resolve_scheme_hex(self, slot: str) -> str | None:
        mapped = self.clr_map.get(slot, slot)
        return self.clr_scheme.get(mapped) or self.clr_scheme.get(slot)

    def find_placeholder(
        self, *types: str, exclude_idx: set[str | None] | None = None
    ) -> PlaceholderSpec | None:
        skip = exclude_idx or set()
        for t in types:
            for ph in self.placeholders:
                if ph.ph_type == t and (ph.ph_type, ph.idx) not in skip:
                    return ph
        return None

    def column_placeholder_pairs(self) -> list[tuple[PlaceholderSpec | None, PlaceholderSpec]]:
        """Return left-to-right `(optional_header_ph, body_ph)` pairs for two-column and Comparison layouts."""
        bodies = [ph for ph in self.placeholders if ph.ph_type in ("body", "obj", "tbl", "chart")]
        if len(bodies) <= 1:
            return [(None, b) for b in bodies]
        sorted_by_x = sorted(
            bodies,
            key=lambda p: (p.x, p.y, int(p.idx) if (p.idx and p.idx.isdigit()) else 999),
        )
        col_groups: list[list[PlaceholderSpec]] = []
        for ph in sorted_by_x:
            if (
                col_groups
                and abs(ph.x - col_groups[-1][0].x) <= 900_000
                and ph.cx > 0
                and col_groups[-1][0].cx > 0
            ):
                col_groups[-1].append(ph)
            else:
                col_groups.append([ph])
        if len(col_groups) >= 2 and any(len(g) > 1 for g in col_groups):
            pairs: list[tuple[PlaceholderSpec | None, PlaceholderSpec]] = []
            for grp in col_groups:
                by_y = sorted(grp, key=lambda p: p.y)
                body_ph = max(grp, key=lambda p: (p.cy, p.cx))
                hdr_cands = [p for p in by_y if p is not body_ph and p.y < body_ph.y]
                pairs.append((hdr_cands[0] if hdr_cands else None, body_ph))
            return pairs
        return [(None, b) for b in sorted_by_x]

    def body_placeholders(self) -> list[PlaceholderSpec]:
        """Return text/content placeholders (`body`/`obj`, never `pic`), collapsing stacked header+body
        columns (e.g., PowerPoint's Comparison layout) to one primary body slot per left-to-right column."""
        return [body for _, body in self.column_placeholder_pairs()]

    def picture_placeholders(self) -> list[PlaceholderSpec]:
        return [ph for ph in self.placeholders if ph.ph_type == "pic"]

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "name": self.name[:80],
            "type": self.layout_type[:32],
            "role": self.role,
            **({"master": posixpath.basename(self.master_part)} if self.master_part else {}),
            "placeholders": [p.to_dict() for p in self.placeholders[:12]],
        }

    def to_compact_dict(self) -> dict[str, Any]:
        """Compact layout descriptor for default `office_inspect` so heavy multi-layout decks do not starve slides (N2)."""
        return {
            "index": self.index,
            "name": self.name[:80],
            "role": self.role,
            **({"master": posixpath.basename(self.master_part)} if self.master_part else {}),
        }


@dataclass
class HarvestedIcon:
    """An accessibility-labeled corporate icon discovered inside a `.pptx`/`.potx` slide pack."""

    icon_id: str
    label: str
    alt_text: str
    category: str
    kind: str
    slide_index: int
    slide_part: str
    shape_id: str
    width_emu: int
    height_emu: int
    aspect_ratio: float
    tags: tuple[str, ...] = ()
    shape_ordinal: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.icon_id,
            "label": self.label,
            **({"alt_text": self.alt_text} if self.alt_text and self.alt_text != self.label else {}),
            **({"category": self.category} if self.category else {}),
            "kind": self.kind,
            "slide_index": self.slide_index,
            "shape_id": self.shape_id,
            "aspect_ratio": round(self.aspect_ratio, 3),
            **({"tags": list(self.tags[:10])} if self.tags else {}),
        }


@dataclass
class TemplateCatalog:
    slide_w: int
    slide_h: int
    aspect: str
    is_template: bool
    theme_name: str
    theme_part: str | None
    master_part: str | None
    clr_scheme: dict[str, str]
    clr_map: dict[str, str]
    major_font: str
    minor_font: str
    master_bg_hex: str | None
    styling_mode: str
    detected_slide_palette: list[str] = field(default_factory=list)
    detected_slide_bg: str | None = None
    detected_surface_hex: str | None = None
    detected_text_hex: str | None = None
    detected_fonts: list[str] = field(default_factory=list)
    layouts: list[LayoutSpec] = field(default_factory=list)
    sample_slides: list[dict[str, Any]] = field(default_factory=list)
    icons: list[HarvestedIcon] = field(default_factory=list)

    def resolve_scheme_hex(self, slot: str) -> str | None:
        mapped = self.clr_map.get(slot, slot)
        return self.clr_scheme.get(mapped) or self.clr_scheme.get(slot)

    def pick_layout(
        self,
        *,
        name_or_role: str | int | None = None,
        prefer_roles: tuple[str, ...] = ("content", "title_only", "blank"),
        allow_fallback: bool = True,
    ) -> LayoutSpec | None:
        if not self.layouts:
            return None
        if isinstance(name_or_role, int):
            if 0 <= name_or_role < len(self.layouts):
                return self.layouts[name_or_role]
            if not allow_fallback:
                return None
        elif isinstance(name_or_role, str) and name_or_role.strip():
            raw = name_or_role.strip()
            if raw.isdigit():
                idx = int(raw)
                if 0 <= idx < len(self.layouts):
                    return self.layouts[idx]
                if not allow_fallback:
                    return None
            low = raw.lower()
            for lay in self.layouts:
                if lay.name.strip().lower() == low:
                    return lay
            norm_role = {
                "title": "cover",
                "title_slide": "cover",
                "cover": "cover",
                "divider": "section",
                "section": "section",
                "section_header": "section",
                "section_divider": "section",
                "two_col": "two_column",
                "two_column": "two_column",
                "two_content": "two_column",
                "comparison": "two_column",
                "title_only": "title_only",
                "blank": "blank",
                "content": "content",
                "picture": "picture",
            }.get(low.replace(" ", "_").replace("-", "_"), low)
            for lay in self.layouts:
                if lay.role == norm_role or lay.layout_type.lower() == low:
                    return lay
            for lay in self.layouts:
                if low in lay.name.strip().lower():
                    return lay
            if not allow_fallback:
                return None

        for role in prefer_roles:
            for lay in self.layouts:
                if lay.role == role:
                    return lay
        return self.layouts[0]

    def to_inspect_dict(self, *, detailed: bool = True) -> dict[str, Any]:
        """Return template metadata; compact layouts when `detailed=False` (default inspect, N2) and all
        full-detail layouts when `detailed=True` (`template_only=True`)."""
        out: dict[str, Any] = {
            "slide_size": {"width_emu": self.slide_w, "height_emu": self.slide_h, "aspect": self.aspect},
            "is_template": self.is_template,
            "styling_mode": self.styling_mode,
            "theme": {
                "name": self.theme_name,
                "colors": dict(self.clr_scheme),
                "heading_font": self.major_font,
                "body_font": self.minor_font,
                "major_font": self.major_font,
                "minor_font": self.minor_font,
                **({"master_bg": self.master_bg_hex} if self.master_bg_hex else {}),
            },
            "layout_count": len(self.layouts),
            "layouts": [lay.to_dict() if detailed else lay.to_compact_dict() for lay in self.layouts],
        }
        if self.detected_slide_palette:
            out["detected_slide_palette"] = self.detected_slide_palette[:10]
        if self.detected_slide_bg:
            out["detected_slide_bg"] = self.detected_slide_bg
        if self.detected_fonts:
            out["detected_fonts"] = self.detected_fonts[:8]
        if self.sample_slides:
            out["sample_slides"] = self.sample_slides[: (30 if detailed else 10)]
        out["icon_count"] = len(self.icons)
        cats = list(dict.fromkeys(ic.category for ic in self.icons if ic.category))[:16]
        if detailed:
            out["icon_categories"] = cats
            out["icons"] = [ic.to_dict() for ic in self.icons[:200]]
        elif self.icons:
            if cats:
                out["icon_categories"] = cats
            out["sample_icons"] = [ic.label for ic in self.icons[:20]]
        return out
