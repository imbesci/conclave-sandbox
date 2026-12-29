"""Corporate PowerPoint (.pptx / .potx) template inspection, theme derivation, layout binding,
image validation, and deep slide cloning for Conclave sandbox deliverables.

Design invariants:
- Safe XML parsing (`resolve_entities=False, no_network=True, huge_tree=False`) on all template parts.
- Supports both standard corporate PowerPoint templates (Slide Master + Slide Layouts + Theme clrScheme/fontScheme)
  and shape-styled exports (e.g., Canva decks) via slide palette/font extraction and lossless slide cloning.
- Handles `.potx` / `.potm` / `.pptm` template packages cleanly, upgrading the presentation main ContentType
  to standard `.pptx` on output while keeping master/layout/theme/media assets intact.
- Never shares `notesSlide`, `comments`, or mutable `chart` parts across cloned slides.
- Deterministic part naming, relationship IDs, and WCAG-verified contrast ratios.
"""

from __future__ import annotations

import copy
import hashlib
import io
import posixpath
import re
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from lxml import etree as LET

from .pptx_icons import ICON_ALIASES as _BUILTIN_ICON_ALIASES
from .pptx_icons import ICON_CATALOG as _BUILTIN_ICON_CATALOG

_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_OREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

_REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_REL_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_REL_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
_REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
_REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
_REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
_REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
_REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

_CT_PPTX_MAIN = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
_CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
_CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
_CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

_TEMPLATE_MAIN_CTS = frozenset(
    {
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
        "application/vnd.ms-powerpoint.template.macroenabled.main+xml",
        "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml",
        "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
        "application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml",
    }
)

_XML_PARSER = LET.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, recover=False)
_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_HEX3_RE = re.compile(r"^[0-9A-Fa-f]{3}$")

MAX_IMAGE_BYTES = 5_000_000
MAX_IMAGE_PIXELS = 25_000_000
MAX_FONT_BYTES = 4_000_000

_SFNT_MAGICS = (b"\x00\x01\x00\x00", b"OTTO", b"true", b"ttcf")


def validate_font_bytes(raw: bytes) -> str:
    """Validate an uploaded TrueType/OpenType (.ttf/.otf/.ttc) font file by size and sfnt magic.
    Returns the canonical file extension ('.ttf', '.otf', or '.ttc')."""
    if not raw or len(raw) > MAX_FONT_BYTES:
        raise ValueError(f"font file must be non-empty and at most {MAX_FONT_BYTES // 1_000_000} MB")
    if len(raw) < 12 or raw[:4] not in _SFNT_MAGICS:
        raise ValueError("unsupported font file; provide a valid TrueType (.ttf) or OpenType (.otf) font")
    if raw[:4] == b"OTTO":
        return ".otf"
    if raw[:4] == b"ttcf":
        return ".ttc"
    return ".ttf"

# PowerPoint's built-in Office default accent hexes (2007–2024, used to detect un-themed Canva/Google Slides exports)
_DEFAULT_OFFICE_ACCENTS = frozenset(
    {
        # Office 2007–2010
        "4F81BD",
        "C0504D",
        "9BBB59",
        "8064A2",
        "4BACC6",
        "F79646",
        # Office 2013–2022
        "4472C4",
        "5B9BD5",
        "ED7D31",
        "A5A5A5",
        "FFC000",
        "70AD47",
        # Office 2023+ (Aptos)
        "156082",
        "E97132",
        "196B24",
        "0F9ED5",
        "A02B93",
        "4EA72E",
    }
)

_SYS_CLR_DEFAULTS = {
    "window": "FFFFFF",
    "windowtext": "000000",
    "btnface": "F0F0F0",
    "btntext": "000000",
    "highlight": "2563EB",
    "highlighttext": "FFFFFF",
}

_CLR_SCHEME_SLOTS = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)


def _parse_xml(raw: bytes) -> LET._Element:
    return LET.fromstring(raw, parser=_XML_PARSER)


def _to_xml_bytes(root: LET._Element) -> bytes:
    return LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _resolve_target(owner_part: str, target: str) -> str:
    tgt = (target or "").split("#", 1)[0].strip()
    if not tgt:
        return ""
    if tgt.startswith("/"):
        norm = posixpath.normpath(tgt.lstrip("/"))
    else:
        norm = posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), tgt))
    if norm.startswith("..") or norm == ".":
        return ""
    return norm


def _resolve_part_key(parts: dict[str, bytes], owner_part: str, target: str) -> str:
    """Resolve an OPC relationship target against `parts` (supporting raw `%20` names, percent-decoded
    names, and OPC case-insensitive matching)."""
    from urllib.parse import unquote

    raw = _resolve_target(owner_part, target)
    if raw and raw in parts:
        return raw
    decoded = _resolve_target(owner_part, unquote(target or ""))
    if decoded and decoded in parts:
        return decoded
    lower_map = {k.lower(): k for k in parts}
    for cand in (raw, decoded):
        if cand and cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return ""


def _rel_path_for(part_path: str) -> str:
    return f"{posixpath.dirname(part_path)}/_rels/{posixpath.basename(part_path)}.rels"


def _rel_target_between(from_part: str, to_part: str) -> str:
    return posixpath.relpath(to_part, posixpath.dirname(from_part))


# ==============================================================================
# COLOR SCIENCE & WCAG CONTRAST HELPERS
# ==============================================================================


def normalize_hex(val: Any) -> str | None:
    if not isinstance(val, str):
        return None
    s = val.strip().lstrip("#")
    if _HEX6_RE.fullmatch(s):
        return s.upper()
    if _HEX3_RE.fullmatch(s):
        return "".join(c * 2 for c in s).upper()
    return None


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _rgb_to_hex(r: float, g: float, b: float) -> str:
    return f"{max(0, min(255, round(r))):02X}{max(0, min(255, round(g))):02X}{max(0, min(255, round(b))):02X}"


def relative_luminance(hex_rgb: str) -> float:
    r, g, b = _hex_to_rgb(hex_rgb)
    chans = []
    for c in (r / 255.0, g / 255.0, b / 255.0):
        chans.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * chans[0] + 0.7152 * chans[1] + 0.0722 * chans[2]


def contrast_ratio(hex1: str, hex2: str) -> float:
    l1 = relative_luminance(hex1)
    l2 = relative_luminance(hex2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def is_dark_color(hex_rgb: str) -> bool:
    return relative_luminance(hex_rgb) < 0.22


def blend_hex(hex1: str, hex2: str, t: float) -> str:
    t = max(0.0, min(1.0, float(t)))
    r1, g1, b1 = _hex_to_rgb(hex1)
    r2, g2, b2 = _hex_to_rgb(hex2)
    return _rgb_to_hex(r1 + (r2 - r1) * t, g1 + (g2 - g1) * t, b1 + (b2 - b1) * t)


def _hex_to_hsl(h: str) -> tuple[float, float, float]:
    r, g, b = (c / 255.0 for c in _hex_to_rgb(h))
    mx, mn = max(r, g, b), min(r, g, b)
    l = (mx + mn) / 2.0
    if mx == mn:
        return 0.0, 0.0, l
    d = mx - mn
    s = d / (2.0 - mx - mn) if l > 0.5 else d / (mx + mn)
    if mx == r:
        hue = ((g - b) / d + (6.0 if g < b else 0.0)) / 6.0
    elif mx == g:
        hue = ((b - r) / d + 2.0) / 6.0
    else:
        hue = ((r - g) / d + 4.0) / 6.0
    return hue * 360.0, s, l


def _hsl_to_hex(hue_deg: float, s: float, l: float) -> str:
    h = (hue_deg % 360.0) / 360.0
    s = max(0.0, min(1.0, s))
    l = max(0.0, min(1.0, l))
    if s == 0.0:
        v = l * 255.0
        return _rgb_to_hex(v, v, v)

    def _hue2rgb(p: float, q: float, t: float) -> float:
        t = t % 1.0
        if t < 1.0 / 6.0:
            return p + (q - p) * 6.0 * t
        if t < 0.5:
            return q
        if t < 2.0 / 3.0:
            return p + (q - p) * (2.0 / 3.0 - t) * 6.0
        return p

    q = l * (1.0 + s) if l < 0.5 else l + s - l * s
    p = 2.0 * l - q
    r = _hue2rgb(p, q, h + 1.0 / 3.0) * 255.0
    g = _hue2rgb(p, q, h) * 255.0
    b = _hue2rgb(p, q, h - 1.0 / 3.0) * 255.0
    return _rgb_to_hex(r, g, b)


def _color_distance_ok(c1: str, c2: str, min_dist: float = 42.0) -> bool:
    r1, g1, b1 = _hex_to_rgb(c1)
    r2, g2, b2 = _hex_to_rgb(c2)
    return ((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2) ** 0.5 >= min_dist


def harmonious_palette_colors(
    accent_hex: str,
    primary_hex: str,
    bg_hex: str,
    surface_hex: str,
    *,
    seed: list[str] | tuple[str, ...] = (),
    count: int = 6,
) -> tuple[str, ...]:
    """Generate a cohesive, high-contrast brand-derived palette without near-surface invisible hues
    or jarring off-hue fallbacks."""
    dark_bg = is_dark_color(bg_hex)
    min_bg = 2.1
    min_surf = 2.1

    def _valid(hx: str | None, cur: list[str]) -> str | None:
        h = normalize_hex(hx)
        if not h or h in cur:
            return None
        if contrast_ratio(h, bg_hex) < min_bg or contrast_ratio(h, surface_hex) < min_surf:
            return None
        if any(not _color_distance_ok(h, prev, 36.0) for prev in cur):
            return None
        return h

    def _harden_dual(hx: str) -> str:
        # Nudge lightness until contrast meets threshold against BOTH bg and surface
        h_deg, s, l = _hex_to_hsl(hx)
        if contrast_ratio(hx, bg_hex) >= min_bg and contrast_ratio(hx, surface_hex) >= min_surf:
            return hx
        steps = [l + d for d in (0.12, 0.22, 0.32, 0.42)] if dark_bg else [l - d for d in (0.10, 0.20, 0.30, 0.40)]
        for nl in steps:
            cand = _hsl_to_hex(h_deg, s, max(0.14, min(0.84, nl)))
            if contrast_ratio(cand, bg_hex) >= min_bg and contrast_ratio(cand, surface_hex) >= min_surf:
                return cand
        return ensure_contrast(hx, bg_hex, 2.4)

    out: list[str] = []
    for raw in seed:
        v = _valid(raw, out)
        if v:
            out.append(v)

    for anchor in (accent_hex, primary_hex):
        h = normalize_hex(anchor)
        if not h:
            continue
        adj = _harden_dual(h)
        if _valid(adj, out):
            out.append(adj)

    # Derive harmonious tonal + analogous + muted-complement variations from `accent_hex`
    ah, asat, al = _hex_to_hsl(normalize_hex(accent_hex) or "2563EB")
    ph, psat, _pl = _hex_to_hsl(normalize_hex(primary_hex) or "0F172A")
    base_s = max(0.28, min(0.76, asat if asat >= 0.18 else max(0.32, psat)))
    # On light themes keep lightness <= 0.36 so every harmonic accent achieves >= 4.5:1 with crisp white text/icons
    base_l = max(0.54, min(0.72, al)) if dark_bg else max(0.24, min(0.35, al))

    harmonic_specs = (
        (ah + 24.0, base_s * 0.90, base_l + (0.08 if dark_bg else 0.02)),   # warm analogous
        (ah - 26.0, base_s * 0.90, base_l - (0.06 if dark_bg else 0.04)),   # deeper analogous
        (ah + 145.0, min(0.55, base_s * 0.78), base_l),                     # muted natural complement
        (ah + 52.0, base_s * 0.78, base_l + (0.04 if dark_bg else -0.03)),  # tertiary warm/cool shift
        (ah + 195.0, min(0.52, base_s * 0.72), base_l),                     # restrained split-complement
        (ph, max(0.18, psat * 0.85), 0.66 if dark_bg else 0.30),            # tonal neutral from primary
    )
    for hh, ss, ll in harmonic_specs:
        if len(out) >= count:
            break
        cand = _harden_dual(_hsl_to_hex(hh, ss, ll))
        if _valid(cand, out):
            out.append(cand)

    # Final safety floor (dark/light neutral shades if palette still short)
    for fb_l in ((0.70, 0.58, 0.80, 0.48) if dark_bg else (0.28, 0.42, 0.18, 0.50)):
        if len(out) >= count:
            break
        cand = _harden_dual(_hsl_to_hex(ah, max(0.15, base_s * 0.5), fb_l))
        if cand not in out and contrast_ratio(cand, bg_hex) >= 1.8 and contrast_ratio(cand, surface_hex) >= 1.8:
            out.append(cand)

    return tuple(out[:count])


def ensure_contrast(
    fg: str,
    bg: str,
    min_ratio: float = 4.5,
    *,
    prefer_light: str = "F8FAFC",
    prefer_dark: str = "0F172A",
) -> str:
    """Adjust `fg` toward light or dark if needed so contrast against `bg` meets WCAG `min_ratio`."""
    if contrast_ratio(fg, bg) >= min_ratio:
        return fg
    target = prefer_light if contrast_ratio(prefer_light, bg) >= contrast_ratio(prefer_dark, bg) else prefer_dark
    for step in range(1, 11):
        cand = blend_hex(fg, target, step / 10.0)
        if contrast_ratio(cand, bg) >= min_ratio:
            return cand
    return target


# ==============================================================================
# IMAGE VALIDATION & ASPECT-RATIO MEASUREMENT
# ==============================================================================


def _parse_png_dims_pure(raw: bytes) -> tuple[int, int]:
    """Parse PNG IHDR dimensions without Pillow (and verify IHDR chunk type & bounds)."""
    import struct

    if len(raw) < 24 or raw[:8] != b"\x89PNG\r\n\x1a\n" or raw[12:16] != b"IHDR":
        raise ValueError("invalid PNG header")
    w, h = struct.unpack(">II", raw[16:24])
    if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
        raise ValueError("PNG dimensions out of safe bounds")
    return w, h


def _parse_jpeg_dims_pure(raw: bytes) -> tuple[int, int]:
    """Parse JPEG SOF marker dimensions without Pillow."""
    import struct

    if len(raw) < 4 or raw[:2] != b"\xff\xd8":
        raise ValueError("invalid JPEG header")
    i = 2
    n = len(raw)
    sof_markers = {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}
    while i < n:
        while i < n and raw[i] != 0xFF:
            i += 1
        while i < n and raw[i] == 0xFF:
            i += 1
        if i >= n:
            break
        marker = raw[i]
        i += 1
        if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
            continue
        if i + 2 > n:
            break
        seg_len = struct.unpack(">H", raw[i : i + 2])[0]
        if seg_len < 2 or i + seg_len > n:
            raise ValueError("truncated JPEG segment")
        if marker in sof_markers:
            if seg_len < 7:
                raise ValueError("invalid JPEG SOF segment")
            h, w = struct.unpack(">HH", raw[i + 3 : i + 7])
            if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
                raise ValueError("JPEG dimensions out of safe bounds")
            return w, h
        i += seg_len
    raise ValueError("JPEG image missing SOF dimensions")


def validate_and_measure_image(raw: bytes) -> tuple[int, int, str]:
    """Validate a PNG or JPEG image (magic bytes, size, decompression bomb guard) and return `(w_px, h_px, ext)`."""
    if not raw or len(raw) > MAX_IMAGE_BYTES:
        raise ValueError(f"image must be non-empty and at most {MAX_IMAGE_BYTES // 1_000_000} MB")
    if raw.startswith(b"\x89PNG\r\n\x1a\n"):
        ext = "png"
    elif raw.startswith(b"\xff\xd8\xff"):
        ext = "jpeg"
    else:
        raise ValueError("unsupported image format; provide a PNG or JPEG image")

    try:
        from PIL import Image
    except ImportError:
        w, h = _parse_png_dims_pure(raw) if ext == "png" else _parse_jpeg_dims_pure(raw)
        return int(w), int(h), ext

    prev_max = Image.MAX_IMAGE_PIXELS
    Image.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS
    try:
        with Image.open(io.BytesIO(raw)) as img:
            w, h = img.size
            fmt = (img.format or "").upper()
            img.verify()
    except Exception as exc:
        raise ValueError(f"invalid or unsafe image file: {exc}") from exc
    finally:
        Image.MAX_IMAGE_PIXELS = prev_max

    if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
        raise ValueError("image dimensions out of safe bounds")
    if ext == "png" and fmt != "PNG":
        raise ValueError("image header does not match PNG format")
    if ext == "jpeg" and fmt not in ("JPEG", "MPO"):
        raise ValueError("image header does not match JPEG format")
    return int(w), int(h), ext


def fit_image_box(
    img_w: int,
    img_h: int,
    box_x: int,
    box_y: int,
    box_w: int,
    box_h: int,
    *,
    fit: str = "contain",
    align_x: str = "ctr",
    align_y: str = "ctr",
) -> tuple[int, int, int, int, tuple[int, int, int, int] | None]:
    """Compute `(x, y, cx, cy, src_rect_100k)` preserving aspect ratio.

    For `fit="contain"`, fits cleanly inside `(box_x, box_y, box_w, box_h)` with `src_rect=None`.
    For `fit="cover"`, fills the entire box and returns DrawingML `<a:srcRect>` crop percentages
    in 1/1000th-percent units (`(l, t, r, b)`).
    """
    if img_w <= 0 or img_h <= 0 or box_w <= 0 or box_h <= 0:
        return box_x, box_y, max(1, box_w), max(1, box_h), None
    img_ar = img_w / img_h
    box_ar = box_w / box_h

    if (fit or "contain").strip().lower() == "cover":
        if abs(img_ar - box_ar) < 1e-3:
            return box_x, box_y, box_w, box_h, None
        if img_ar > box_ar:
            # Image wider than box -> crop left & right
            keep = box_ar / img_ar
            crop = round((1.0 - keep) * 50_000)
            return box_x, box_y, box_w, box_h, (crop, 0, crop, 0)
        # Image taller than box -> crop top & bottom
        keep = img_ar / box_ar
        crop = round((1.0 - keep) * 50_000)
        return box_x, box_y, box_w, box_h, (0, crop, 0, crop)

    # Contain: shrink to fit without distortion
    if img_ar >= box_ar:
        out_w = box_w
        out_h = max(1, round(box_w / img_ar))
    else:
        out_h = box_h
        out_w = max(1, round(box_h * img_ar))

    if align_x == "l":
        out_x = box_x
    elif align_x == "r":
        out_x = box_x + (box_w - out_w)
    else:
        out_x = box_x + (box_w - out_w) // 2

    if align_y == "t":
        out_y = box_y
    elif align_y == "b":
        out_y = box_y + (box_h - out_h)
    else:
        out_y = box_y + (box_h - out_h) // 2

    return out_x, out_y, out_w, out_h, None


# ==============================================================================
# TEMPLATE & LAYOUT INSPECTION DATA STRUCTURES
# ==============================================================================


@dataclass(frozen=True)
class PlaceholderSpec:
    ph_type: str  # ctrTitle, title, subTitle, body, obj, pic, tbl, chart, dt, ftr, sldNum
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

    def find_placeholder(self, *types: str, exclude_idx: set[str | None] | None = None) -> PlaceholderSpec | None:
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
            if col_groups and abs(ph.x - col_groups[-1][0].x) <= 900_000 and ph.cx > 0 and col_groups[-1][0].cx > 0:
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
    kind: str  # "vector_shape" | "vector_group" | "svg_picture" | "raster_picture"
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
    styling_mode: str  # "theme_master" | "slide_shapes"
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
            # 1. Exact layout name match
            for lay in self.layouts:
                if lay.name.strip().lower() == low:
                    return lay
            # 2. Exact role or OOXML layout_type match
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
            # 3. Substring layout name match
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


def _extract_solid_fill_hex(
    el: LET._Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
) -> str | None:
    if el is None:
        return None
    sf = el.find(f"{{{_NS_A}}}solidFill")
    if sf is None:
        return None
    srgb = sf.find(f"{{{_NS_A}}}srgbClr")
    if srgb is not None:
        return normalize_hex(srgb.get("val"))
    sch = sf.find(f"{{{_NS_A}}}schemeClr")
    if sch is not None:
        val = (sch.get("val") or "").strip()
        mapped = clr_map.get(val, val)
        return clr_scheme.get(mapped) or clr_scheme.get(val)
    sysc = sf.find(f"{{{_NS_A}}}sysClr")
    if sysc is not None:
        return normalize_hex(sysc.get("lastClr")) or _SYS_CLR_DEFAULTS.get((sysc.get("val") or "").lower())
    return None


def _extract_bg_hex(root: LET._Element, clr_scheme: dict[str, str], clr_map: dict[str, str]) -> str | None:
    bg = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}bg")
    if bg is None:
        return None
    bg_pr = bg.find(f"{{{_NS_P}}}bgPr")
    if bg_pr is not None:
        h = _extract_solid_fill_hex(bg_pr, clr_scheme, clr_map)
        if h:
            return h
    bg_ref = bg.find(f"{{{_NS_P}}}bgRef")
    if bg_ref is not None:
        srgb = bg_ref.find(f"{{{_NS_A}}}srgbClr")
        if srgb is not None:
            return normalize_hex(srgb.get("val"))
        sch = bg_ref.find(f"{{{_NS_A}}}schemeClr")
        if sch is not None:
            val = (sch.get("val") or "").strip()
            mapped = clr_map.get(val, val)
            return clr_scheme.get(mapped) or clr_scheme.get(val)
    return None


def _extract_xfrm_bounds(sp: LET._Element) -> tuple[int, int, int, int]:
    xfrm = sp.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
    if xfrm is None:
        xfrm = sp.find(f"{{{_NS_P}}}xfrm")
    if xfrm is None:
        return 0, 0, 0, 0
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return 0, 0, 0, 0
    try:
        return int(off.get("x", "0")), int(off.get("y", "0")), int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    except ValueError:
        return 0, 0, 0, 0


def _extract_placeholders(
    root: LET._Element,
    master_ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] | None = None,
) -> list[PlaceholderSpec]:
    out: list[PlaceholderSpec] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return out
    for node in sp_tree:
        tag = node.tag
        if tag not in (f"{{{_NS_P}}}sp", f"{{{_NS_P}}}graphicFrame", f"{{{_NS_P}}}pic"):
            continue
        nv_pr = node.find(f".//{{{_NS_P}}}nvPr")
        if nv_pr is None:
            continue
        ph = nv_pr.find(f"{{{_NS_P}}}ph")
        if ph is None:
            continue
        ph_type = (ph.get("type") or "obj").strip()
        idx = ph.get("idx")
        cnv = node.find(f".//{{{_NS_P}}}cNvPr")
        name = ((cnv.get("name") or ph_type) if cnv is not None else ph_type).strip()[:64]
        x, y, cx, cy = _extract_xfrm_bounds(node)
        if (cx <= 0 or cy <= 0) and master_ph_bounds:
            inherited = (
                master_ph_bounds.get((ph_type, idx))
                or master_ph_bounds.get((ph_type, None))
                or (master_ph_bounds.get(("body", None)) if ph_type == "obj" else None)
            )
            if inherited:
                x, y, cx, cy = inherited
        out.append(PlaceholderSpec(ph_type=ph_type, idx=idx, name=name, x=x, y=y, cx=cx, cy=cy))
    return out


def _extract_pic_boxes(root: LET._Element) -> tuple[tuple[int, int, int, int], ...]:
    """Return `(x, y, cx, cy)` boxes for non-placeholder `<p:pic>` elements on a master or layout."""
    out: list[tuple[int, int, int, int]] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ()
    for pic in sp_tree.findall(f".//{{{_NS_P}}}pic"):
        if pic.find(f".//{{{_NS_P}}}ph") is not None:
            continue
        x, y, cx, cy = _extract_xfrm_bounds(pic)
        if cx > 0 and cy > 0:
            out.append((x, y, cx, cy))
    return tuple(out)


def _extract_footer_text_boxes(root: LET._Element, slide_h: int) -> tuple[tuple[int, int, int, int], ...]:
    """Return `(x, y, cx, cy)` boxes for non-placeholder static text shapes in the bottom band of a master/layout."""
    out: list[tuple[int, int, int, int]] = []
    sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ()
    min_y = int(slide_h * 0.78)
    for sp in sp_tree.findall(f".//{{{_NS_P}}}sp"):
        if sp.find(f".//{{{_NS_P}}}ph") is not None:
            continue
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{_NS_A}}}t")).strip()
        if not txt:
            continue
        x, y, cx, cy = _extract_xfrm_bounds(sp)
        if cx > 0 and cy > 0 and y >= min_y:
            out.append((x, y, cx, cy))
    return tuple(out)


def _infer_layout_role(
    layout_type: str,
    layout_name: str,
    phs: list[PlaceholderSpec],
    *,
    slide_w: int = 12_192_000,
    slide_h: int = 6_858_000,
) -> str:
    ltype = (layout_type or "").strip().lower()
    lname = (layout_name or "").strip().lower()
    ph_types = {p.ph_type for p in phs}
    text_phs = [p for p in phs if p.ph_type in ("body", "obj", "tbl", "chart")]
    pic_phs = [p for p in phs if p.ph_type == "pic"]
    content_phs = text_phs + pic_phs

    # Distinguish real content body placeholders from tiny header/caption strips (e.g. Canva CUSTOM_9/11)
    real_body_phs = [
        p
        for p in text_phs
        if (p.cx <= 0 or p.cy <= 0) or (p.cx >= int(slide_w * 0.25) and p.cy >= int(slide_h * 0.28))
    ]

    if ltype in ("title", "ctrtitle") or "ctrTitle" in ph_types or any(k in lname for k in ("title slide", "cover", "front page")):
        return "cover"
    if ltype in ("sechead", "sechdr") or any(k in lname for k in ("section", "divider", "chapter")):
        return "section"
    if ltype == "blank" or lname == "blank" or (not content_phs and "title" not in ph_types and "ctrTitle" not in ph_types):
        return "blank"
    if ltype in ("pictx", "txandmedia") or (pic_phs and len(text_phs) <= 1):
        return "picture"
    if (
        ltype in ("twoobj", "twotxtwoobj", "objtx", "txandobj", "objandtwoobj", "twoobjandobj")
        or len(real_body_phs) >= 2
    ) and (len(real_body_phs) >= 2 or any(k in lname for k in ("two", "2 col", "comparison", "split"))):
        return "two_column"
    if ltype == "titleonly" or ("title" in ph_types and not content_phs) or "title only" in lname:
        return "title_only"
    if ltype in ("obj", "tx", "chart", "tbl", "dgm", "chartandtx"):
        return "content"
    if "title" in ph_types and real_body_phs:
        # Reject layouts whose title sits in a narrow side strip alongside a non-content header body
        title_p = next((p for p in phs if p.ph_type == "title"), None)
        if title_p is None or title_p.cx <= 0 or title_p.cx >= int(slide_w * 0.45):
            return "content"
    return "custom"


def _rects_overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    if aw <= 0 or ah <= 0 or bw <= 0 or bh <= 0:
        return False
    return not (ax + aw <= bx or bx + bw <= ax or ay + ah <= by or by + bh <= ay)


def _compute_content_box(
    slide_w: int,
    slide_h: int,
    phs: list[PlaceholderSpec],
) -> tuple[int, int, int, int]:
    """Compute a safe `(x, y, w, h)` body region that avoids title (including side titles on Caption layouts, L5),
    logo, and footer placeholders."""
    margin_x = max(457_200, int(slide_w * 0.052))  # ~0.5"-0.7"
    default_top = int(slide_h * 0.19)
    default_bot = int(slide_h * 0.90)

    title_boxes = [
        (p.x, p.y, p.cx, p.cy)
        for p in phs
        if p.ph_type in ("title", "ctrTitle") and p.cx > 0 and p.cy > 0
    ]

    content_phs = [
        p
        for p in phs
        if p.ph_type in ("body", "obj", "tbl", "chart", "pic")
        and p.cx >= int(slide_w * 0.20)
        and p.cy >= int(slide_h * 0.25)
    ]
    if content_phs:
        min_x = min(p.x for p in content_phs)
        min_y = min(p.y for p in content_phs)
        max_x = max(p.x + p.cx for p in content_phs)
        max_y = max(p.y + p.cy for p in content_phs)
        union_box = (
            max(0, min(min_x, slide_w - 1_000_000)),
            max(0, min(min_y, slide_h - 1_000_000)),
            min(slide_w - max(0, min_x), max(1_000_000, max_x - min_x)),
            min(slide_h - max(0, min_y), max(1_000_000, max_y - min_y)),
        )
        # L5: On side-title layouts ("Picture with Caption" / "Content with Caption"), the bounding union of
        # a left caption + right media box envelops the left-side title placeholder. Prefer the largest
        # non-overlapping content placeholder instead!
        if title_boxes and any(_rects_overlap(union_box, tb) for tb in title_boxes):
            non_overlap = [
                p for p in content_phs if not any(_rects_overlap((p.x, p.y, p.cx, p.cy), tb) for tb in title_boxes)
            ]
            if non_overlap:
                best = max(non_overlap, key=lambda p: p.cx * p.cy)
                bx = max(0, min(best.x, slide_w - 1_000_000))
                by = max(0, min(best.y, slide_h - 1_000_000))
                return bx, by, min(slide_w - bx, best.cx), min(slide_h - by, best.cy)
        return union_box

    top = default_top
    for p in phs:
        if p.ph_type in ("title", "ctrTitle") and p.cy > 0 and p.y + p.cy < int(slide_h * 0.45):
            top = max(top, p.y + p.cy + int(slide_h * 0.025))
    bot = default_bot
    for p in phs:
        if p.ph_type in ("ftr", "dt", "sldNum") and p.y > int(slide_h * 0.78):
            bot = min(bot, p.y - int(slide_h * 0.02))
    if bot - top < int(slide_h * 0.35):
        top, bot = default_top, default_bot
    return margin_x, top, max(1_000_000, slide_w - 2 * margin_x), max(1_000_000, bot - top)


def _aspect_label(w: int, h: int) -> str:
    if h <= 0:
        return "16:9"
    ratio = w / h
    if abs(ratio - 16 / 9) < 0.04:
        return "16:9"
    if abs(ratio - 4 / 3) < 0.04:
        return "4:3"
    if abs(ratio - 16 / 10) < 0.04:
        return "16:10"
    return f"{w / 914_400:.2f}x{h / 914_400:.2f}in"


def _parse_theme_xml(raw: bytes) -> tuple[str, dict[str, str], str, str]:
    """Parse `<a:theme>` into `(theme_name, clr_scheme, major_font, minor_font)`."""
    theme_name = "Office"
    clr_scheme: dict[str, str] = {}
    major_font = "Calibri"
    minor_font = "Calibri"
    try:
        troot = _parse_xml(raw)
        theme_name = (troot.get("name") or "Theme").strip()[:64] or "Theme"
        cs = troot.find(f"{{{_NS_A}}}themeElements/{{{_NS_A}}}clrScheme")
        if cs is not None:
            for slot in _CLR_SCHEME_SLOTS:
                el = cs.find(f"{{{_NS_A}}}{slot}")
                if el is None:
                    continue
                srgb = el.find(f"{{{_NS_A}}}srgbClr")
                if srgb is not None and (h := normalize_hex(srgb.get("val"))):
                    clr_scheme[slot] = h
                    continue
                sysc = el.find(f"{{{_NS_A}}}sysClr")
                if sysc is not None:
                    h = normalize_hex(sysc.get("lastClr")) or _SYS_CLR_DEFAULTS.get((sysc.get("val") or "").lower())
                    if h:
                        clr_scheme[slot] = h
        fs = troot.find(f"{{{_NS_A}}}themeElements/{{{_NS_A}}}fontScheme")
        if fs is not None:
            maj = fs.find(f"{{{_NS_A}}}majorFont/{{{_NS_A}}}latin")
            minf = fs.find(f"{{{_NS_A}}}minorFont/{{{_NS_A}}}latin")
            if maj is not None:
                tf = (maj.get("typeface") or "").strip()[:64]
                if tf and not tf.startswith("+"):
                    major_font = tf
            if minf is not None:
                tf = (minf.get("typeface") or "").strip()[:64]
                if tf and not tf.startswith("+"):
                    minor_font = tf
    except Exception:  # noqa: BLE001, S110
        pass
    return theme_name, clr_scheme, major_font, minor_font


def _default_clr_map() -> dict[str, str]:
    return {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "accent1": "accent1",
        "accent2": "accent2",
        "accent3": "accent3",
        "accent4": "accent4",
        "accent5": "accent5",
        "accent6": "accent6",
        "hlink": "hlink",
        "folHlink": "folHlink",
    }


def _apply_clr_map_override(base_map: dict[str, str], root: LET._Element) -> dict[str, str]:
    """Honor `<p:clrMapOvr><a:overrideClrMapping .../>` on a Slide Layout or Slide."""
    out = dict(base_map)
    ovr = root.find(f"{{{_NS_P}}}clrMapOvr/{{{_NS_A}}}overrideClrMapping")
    if ovr is not None:
        for k in list(out.keys()):
            v = ovr.get(k)
            if v:
                out[k] = v
    return out


def _remove_section_lst(pres_root: LET._Element) -> None:
    """Remove stale `<p14:sectionLst>` along with its enclosing `<p:ext>` (and empty `<p:extLst>`)."""
    for sec_lst in list(pres_root.findall(f".//{{{_NS_P14}}}sectionLst")):
        ext_el = sec_lst.getparent()
        if ext_el is None:
            continue
        ext_lst = ext_el.getparent()
        if ext_el.tag == f"{{{_NS_P}}}ext" and ext_lst is not None:
            ext_lst.remove(ext_el)
            if len(ext_lst) == 0 and ext_lst.getparent() is not None:
                ext_lst.getparent().remove(ext_lst)
        else:
            ext_el.remove(sec_lst)


def inspect_pptx_template(parts: dict[str, bytes]) -> TemplateCatalog:
    """Inspect a `.pptx`/`.potx` archive's parts to extract all Slide Masters, Themes, Layouts, and styling signals."""
    slide_w, slide_h = 12_192_000, 6_858_000
    is_template = False

    if "[Content_Types].xml" in parts:
        try:
            ct_root = _parse_xml(parts["[Content_Types].xml"])
            for ov in ct_root.findall(f"{{{_NS_CT}}}Override"):
                if (ov.get("ContentType") or "").lower() in _TEMPLATE_MAIN_CTS:
                    is_template = True
                    break
        except Exception:  # noqa: BLE001, S110
            pass

    pres_root: LET._Element | None = None
    pres_rels: dict[str, tuple[str, str]] = {}
    if "ppt/presentation.xml" in parts:
        try:
            pres_root = _parse_xml(parts["ppt/presentation.xml"])
            sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
            if sld_sz is not None:
                cw = int(sld_sz.get("cx", str(slide_w)))
                ch = int(sld_sz.get("cy", str(slide_h)))
                if 1_000_000 <= cw <= 50_000_000 and 1_000_000 <= ch <= 50_000_000:
                    slide_w, slide_h = cw, ch
        except Exception:  # noqa: BLE001, S110
            pass

    if "ppt/_rels/presentation.xml.rels" in parts:
        try:
            rroot = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
            for rel in rroot.findall(f"{{{_NS_REL}}}Relationship"):
                rid = rel.get("Id", "")
                rtype = rel.get("Type", "")
                tgt = _resolve_target("ppt/presentation.xml", rel.get("Target", ""))
                if rid and tgt:
                    pres_rels[rid] = (rtype, tgt)
        except Exception:  # noqa: BLE001, S110
            pass

    # Collect ALL Slide Masters in presentation order (M5: multi-master corporate decks)
    ordered_masters: list[str] = []
    if pres_root is not None:
        for sm_id in pres_root.findall(f"{{{_NS_P}}}sldMasterIdLst/{{{_NS_P}}}sldMasterId"):
            rid = sm_id.get(f"{{{_NS_OREL}}}id", "")
            if rid in pres_rels and pres_rels[rid][1] in parts and pres_rels[rid][1] not in ordered_masters:
                ordered_masters.append(pres_rels[rid][1])
    for k in sorted(parts):
        if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", k) and k not in ordered_masters:
            ordered_masters.append(k)

    fallback_themes = sorted(k for k in parts if re.fullmatch(r"ppt/theme/theme\d+\.xml", k))
    default_theme_part = fallback_themes[0] if fallback_themes else None

    master_info: dict[str, dict[str, Any]] = {}
    ordered_layout_parts: list[tuple[str, str]] = []
    seen_layouts: set[str] = set()

    for mpart in ordered_masters:
        m_rels: dict[str, tuple[str, str]] = {}
        m_theme_part: str | None = None
        mr_path = _rel_path_for(mpart)
        if mr_path in parts:
            try:
                for rel in _parse_xml(parts[mr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    rid = rel.get("Id", "")
                    rtype = rel.get("Type", "")
                    tgt = _resolve_target(mpart, rel.get("Target", ""))
                    if rid and tgt:
                        m_rels[rid] = (rtype, tgt)
                        if rtype.endswith("/theme") and tgt in parts and m_theme_part is None:
                            m_theme_part = tgt
            except Exception:  # noqa: BLE001, S110
                pass
        if m_theme_part is None:
            m_theme_part = default_theme_part
        if m_theme_part and m_theme_part in parts:
            t_name, c_scheme, maj_f, min_f = _parse_theme_xml(parts[m_theme_part])
        else:
            t_name, c_scheme, maj_f, min_f = "Office", {}, "Calibri", "Calibri"

        c_map = _default_clr_map()
        m_bg: str | None = None
        m_ph_bounds: dict[tuple[str, str | None], tuple[int, int, int, int]] = {}
        m_pic_boxes: tuple[tuple[int, int, int, int], ...] = ()
        m_footer_boxes: tuple[tuple[int, int, int, int], ...] = ()
        mroot: LET._Element | None = None
        try:
            mroot = _parse_xml(parts[mpart])
            cm = mroot.find(f"{{{_NS_P}}}clrMap")
            if cm is not None:
                for k in list(c_map.keys()):
                    v = cm.get(k)
                    if v:
                        c_map[k] = v
            m_bg = _extract_bg_hex(mroot, c_scheme, c_map)
            for mph in _extract_placeholders(mroot):
                if mph.cx > 0 and mph.cy > 0:
                    m_ph_bounds[(mph.ph_type, mph.idx)] = (mph.x, mph.y, mph.cx, mph.cy)
                    m_ph_bounds.setdefault((mph.ph_type, None), (mph.x, mph.y, mph.cx, mph.cy))
            m_pic_boxes = _extract_pic_boxes(mroot)
            m_footer_boxes = _extract_footer_text_boxes(mroot, slide_h)
            for lid in mroot.findall(f"{{{_NS_P}}}sldLayoutIdLst/{{{_NS_P}}}sldLayoutId"):
                rid = lid.get(f"{{{_NS_OREL}}}id", "")
                if rid in m_rels and m_rels[rid][1] in parts:
                    lpart = m_rels[rid][1]
                    if lpart not in seen_layouts:
                        seen_layouts.add(lpart)
                        ordered_layout_parts.append((lpart, mpart))
        except Exception:  # noqa: BLE001, S110
            pass

        master_info[mpart] = {
            "theme_part": m_theme_part,
            "theme_name": t_name,
            "clr_scheme": c_scheme,
            "clr_map": c_map,
            "major_font": maj_f,
            "minor_font": min_f,
            "bg_hex": m_bg,
            "ph_bounds": m_ph_bounds,
            "pic_boxes": m_pic_boxes,
            "footer_boxes": m_footer_boxes,
            "mroot": mroot,
        }

    master_part = ordered_masters[0] if ordered_masters else None
    primary_m = master_info.get(master_part or "", {})
    theme_part = primary_m.get("theme_part") or default_theme_part
    if primary_m:
        theme_name = primary_m["theme_name"]
        clr_scheme = primary_m["clr_scheme"]
        clr_map = primary_m["clr_map"]
        major_font = primary_m["major_font"]
        minor_font = primary_m["minor_font"]
        master_bg_hex = primary_m["bg_hex"]
    elif theme_part and theme_part in parts:
        theme_name, clr_scheme, major_font, minor_font = _parse_theme_xml(parts[theme_part])
        clr_map = _default_clr_map()
        master_bg_hex = None
    else:
        theme_name, clr_scheme, major_font, minor_font = "Office", {}, "Calibri", "Calibri"
        clr_map = _default_clr_map()
        master_bg_hex = None

    extra_layouts = sorted(
        (k for k in parts if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", k) and k not in seen_layouts),
        key=lambda p: int(re.search(r"(\d+)\.xml$", p).group(1)),  # type: ignore[union-attr]
    )
    for k in extra_layouts:
        seen_layouts.add(k)
        ordered_layout_parts.append((k, master_part or ""))

    layouts: list[LayoutSpec] = []
    layout_by_part: dict[str, LayoutSpec] = {}
    for idx, (lpart, hint_master) in enumerate(ordered_layout_parts):
        try:
            owner_master = hint_master
            lr_path = _rel_path_for(lpart)
            if lr_path in parts:
                try:
                    for rel in _parse_xml(parts[lr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                        if rel.get("Type") == _REL_SLIDE_MASTER:
                            mtgt = _resolve_target(lpart, rel.get("Target", ""))
                            if mtgt in master_info:
                                owner_master = mtgt
                            break
                except Exception:  # noqa: BLE001, S110
                    pass

            minfo = master_info.get(owner_master) or primary_m
            l_clr_scheme = minfo.get("clr_scheme", clr_scheme)
            l_base_map = minfo.get("clr_map", clr_map)
            l_maj_font = minfo.get("major_font", major_font)
            l_min_font = minfo.get("minor_font", minor_font)
            l_m_bg = minfo.get("bg_hex", master_bg_hex)
            l_m_ph_bounds = minfo.get("ph_bounds", {})
            l_m_pics = minfo.get("pic_boxes", ())
            l_m_ftrs = minfo.get("footer_boxes", ())

            lroot = _parse_xml(parts[lpart])
            l_clr_map = _apply_clr_map_override(l_base_map, lroot)
            csld = lroot.find(f"{{{_NS_P}}}cSld")
            lname = ((csld.get("name") if csld is not None else "") or f"Layout {idx + 1}").strip()[:80] or f"Layout {idx + 1}"
            ltype = (lroot.get("type") or "").strip()[:32]
            # L1: When a layout overrides clrMap without its own <p:bg>, re-evaluate the master's <p:bg>
            # against the layout's overridden clrMap so <a:schemeClr val="bg1"/> resolves accurately.
            lbg = _extract_bg_hex(lroot, l_clr_scheme, l_clr_map)
            if lbg is None and minfo.get("mroot") is not None:
                lbg = _extract_bg_hex(minfo["mroot"], l_clr_scheme, l_clr_map)
            if lbg is None:
                lbg = l_m_bg
            phs = _extract_placeholders(lroot, l_m_ph_bounds)
            role = _infer_layout_role(ltype, lname, phs, slide_w=slide_w, slide_h=slide_h)
            cbox = _compute_content_box(slide_w, slide_h, phs)
            l_pics = tuple(list(l_m_pics) + list(_extract_pic_boxes(lroot)))
            l_ftrs = tuple(list(l_m_ftrs) + list(_extract_footer_text_boxes(lroot, slide_h)))
            spec = LayoutSpec(
                index=idx,
                name=lname,
                layout_type=ltype,
                role=role,
                part=lpart,
                master_part=owner_master,
                bg_hex=lbg,
                placeholders=tuple(phs),
                content_box=cbox,
                clr_scheme=dict(l_clr_scheme),
                clr_map=dict(l_clr_map),
                major_font=l_maj_font,
                minor_font=l_min_font,
                master_pic_boxes=l_pics,
                master_footer_boxes=l_ftrs,
            )
            layouts.append(spec)
            layout_by_part[lpart] = spec
        except Exception:  # noqa: BLE001, S112
            continue

    ordered_slides: list[str] = []
    if pres_root is not None:
        for sid_el in pres_root.findall(f"{{{_NS_P}}}sldIdLst/{{{_NS_P}}}sldId"):
            rid = sid_el.get(f"{{{_NS_OREL}}}id", "")
            if rid in pres_rels and pres_rels[rid][1] in parts:
                ordered_slides.append(pres_rels[rid][1])

    sample_slides: list[dict[str, Any]] = []
    bg_counter: Counter[str] = Counter()
    content_bg_counter: Counter[str] = Counter()
    fill_counter: Counter[str] = Counter()
    shape_fill_counter: Counter[str] = Counter()
    text_color_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    blank_slide_count = 0

    for si, spath in enumerate(ordered_slides[:20]):
        try:
            sroot = _parse_xml(parts[spath])
        except Exception:  # noqa: BLE001, S112
            continue
        slayout: LayoutSpec | None = None
        sr_path = _rel_path_for(spath)
        if sr_path in parts:
            try:
                for rel in _parse_xml(parts[sr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                    if rel.get("Type") == _REL_SLIDE_LAYOUT:
                        ltgt = _resolve_target(spath, rel.get("Target", ""))
                        slayout = layout_by_part.get(ltgt)
                        break
            except Exception:  # noqa: BLE001, S110
                pass
        if slayout is None or slayout.role == "blank":
            blank_slide_count += 1

        sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        shapes_n = len(sp_tree.findall(f".//{{{_NS_P}}}sp")) if sp_tree is not None else 0
        tables_n = len(sroot.findall(f".//{{{_NS_A}}}tbl"))
        pics_n = len(sroot.findall(f".//{{{_NS_P}}}pic"))

        title_preview = ""
        for t_el in sroot.findall(f".//{{{_NS_A}}}t"):
            txt = (t_el.text or "").strip()
            if txt:
                title_preview = txt[:80]
                break

        sample_slides.append(
            {
                "slide_index": si,
                "layout_name": (slayout.name if slayout else "Unknown")[:80],
                "layout_role": slayout.role if slayout else "blank",
                "title": title_preview,
                "shape_count": shapes_n,
                "table_count": tables_n,
                "image_count": pics_n,
            }
        )

        if si < 10:
            sbg = _extract_bg_hex(sroot, clr_scheme, clr_map)
            eff_sbg = (
                sbg
                or (slayout.bg_hex if slayout and slayout.bg_hex else None)
                or master_bg_hex
            )
            if eff_sbg:
                bg_counter[eff_sbg] += 1
                if si >= 1:
                    content_bg_counter[eff_sbg] += 1
            for srgb in sroot.findall(f".//{{{_NS_A}}}solidFill/{{{_NS_A}}}srgbClr")[:120]:
                h = normalize_hex(srgb.get("val"))
                if h and h not in ("FFFFFF", "000000"):
                    fill_counter[h] += 1
            for sp_pr in sroot.findall(f".//{{{_NS_P}}}spPr")[:100]:
                h = _extract_solid_fill_hex(sp_pr, clr_scheme, clr_map)
                if h:
                    shape_fill_counter[h] += 1
            for rpr in sroot.findall(f".//{{{_NS_A}}}rPr")[:120]:
                h = _extract_solid_fill_hex(rpr, clr_scheme, clr_map)
                if h:
                    text_color_counter[h] += 1
            for lat in sroot.findall(f".//{{{_NS_A}}}latin")[:120]:
                tf = (lat.get("typeface") or "").strip()[:64]
                if tf and not tf.startswith("+"):
                    font_counter[tf] += 1

    detected_palette = [c for c, _ in fill_counter.most_common(10)]
    # Prefer content slides (si >= 1) over cover slide (si == 0) so a dark branded cover does not
    # overwrite light/tinted content slide backgrounds (M4).
    detected_bg = (
        content_bg_counter.most_common(1)[0][0]
        if content_bg_counter
        else (bg_counter.most_common(1)[0][0] if bg_counter else None)
    )
    detected_fonts = [f for f, _ in font_counter.most_common(8)]

    eff_det_bg = detected_bg or master_bg_hex or clr_scheme.get(clr_map.get("bg1", "lt1")) or "FFFFFF"
    detected_text_hex: str | None = None
    for tc, _ in text_color_counter.most_common(8):
        if contrast_ratio(tc, eff_det_bg) >= 3.5:
            detected_text_hex = tc
            break
    detected_surface_hex: str | None = None
    eff_bg_dark = is_dark_color(eff_det_bg)
    eff_bg_lum = relative_luminance(eff_det_bg)
    bg_h, _, _ = _hex_to_hsl(eff_det_bg)
    for sc, _ in shape_fill_counter.most_common(12):
        if sc == eff_det_bg or is_dark_color(sc) != eff_bg_dark:
            continue
        sr, sg, sb = int(sc[0:2], 16) / 255.0, int(sc[2:4], 16) / 255.0, int(sc[4:6], 16) / 255.0
        chroma = max(sr, sg, sb) - min(sr, sg, sb)
        sc_h, _, _ = _hex_to_hsl(sc)
        # _hex_to_hsl returns hue in degrees [0, 360)
        hue_diff = min(abs(sc_h - bg_h), 360.0 - abs(sc_h - bg_h))
        # Card surfaces must be neutral/low-chroma or softly hue-matched — never bright saturated accents (M4).
        # Use RGB chroma (not HSL saturation, which spikes to 1.0 for near-white tints like FFFDFC).
        if chroma > 0.22 and not (chroma <= 0.30 and hue_diff <= 42.0):
            continue
        sc_lum = relative_luminance(sc)
        if not eff_bg_dark:
            if sc_lum >= 0.82 and sc_lum > eff_bg_lum + 0.06:
                detected_surface_hex = sc
                break
        else:
            if sc_lum <= 0.25 and abs(sc_lum - eff_bg_lum) >= 0.015:
                detected_surface_hex = sc
                break

    # H3: Trust a real non-default clrScheme (including Conclave's own decks) before falling back to
    # Canva/shape heuristics; still detect shape-styled decks (e.g. Canva/Google Slides exports) when
    # sample slides overwhelmingly use BLANK layouts with default Office theme colors/fonts.
    has_typed_layouts = any(
        l.role in ("cover", "content", "section", "two_column", "title_only") and l.placeholders for l in layouts
    )
    accents_set = {clr_scheme.get(f"accent{i}") for i in range(1, 7) if clr_scheme.get(f"accent{i}")}
    looks_default_office = (not accents_set or accents_set.issubset(_DEFAULT_OFFICE_ACCENTS)) and (
        major_font.lower() in ("calibri", "calibri light", "aptos display", "aptos")
        or (major_font.lower() == "arial" and theme_name.strip().lower() in ("office theme", "office"))
    )
    sample_n = len(ordered_slides[:20])
    most_blank_slides = bool(sample_n) and blank_slide_count >= max(1, int(sample_n * 0.75))
    theme_bg1 = master_bg_hex or clr_scheme.get(clr_map.get("bg1", "lt1")) or "FFFFFF"
    theme_font_set = {major_font.lower(), minor_font.lower()}
    diverges_from_theme = (
        not has_typed_layouts
        and detected_bg is not None
        and detected_bg != theme_bg1
        and (not detected_fonts or detected_fonts[0].lower() not in theme_font_set)
    )
    if (fill_counter or text_color_counter) and (
        ((not has_typed_layouts or most_blank_slides) and looks_default_office)
        or diverges_from_theme
    ):
        styling_mode = "slide_shapes"
    else:
        styling_mode = "theme_master"

    icons, icon_sheet_counts = harvest_pptx_icons(parts, ordered_slides, slide_w, slide_h)
    sample_by_idx = {int(s["slide_index"]): s for s in sample_slides}
    for s_idx, cnt in sorted(icon_sheet_counts.items()):
        if s_idx in sample_by_idx:
            sample_by_idx[s_idx]["is_icon_sheet"] = True
            sample_by_idx[s_idx]["icon_count"] = cnt
        elif len(sample_slides) < 30:
            # Icon library slides often live at the back of corporate packs (e.g. slide 35+); surface them!
            spath = ordered_slides[s_idx]
            title_preview = ""
            try:
                sroot = _parse_xml(parts[spath])
                for t_el in sroot.findall(f".//{{{_NS_A}}}t"):
                    txt = (t_el.text or "").strip()
                    if txt:
                        title_preview = txt[:80]
                        break
            except Exception:  # noqa: BLE001, S110
                pass
            sample_slides.append(
                {
                    "slide_index": s_idx,
                    "layout_name": "Icon Library",
                    "layout_role": "blank",
                    "title": title_preview or "Corporate Icons",
                    "is_icon_sheet": True,
                    "icon_count": cnt,
                }
            )

    return TemplateCatalog(
        slide_w=slide_w,
        slide_h=slide_h,
        aspect=_aspect_label(slide_w, slide_h),
        is_template=is_template,
        theme_name=theme_name,
        theme_part=theme_part,
        master_part=master_part,
        clr_scheme=clr_scheme,
        clr_map=clr_map,
        major_font=major_font,
        minor_font=minor_font,
        master_bg_hex=master_bg_hex,
        styling_mode=styling_mode,
        detected_slide_palette=detected_palette,
        detected_slide_bg=detected_bg,
        detected_surface_hex=detected_surface_hex,
        detected_text_hex=detected_text_hex,
        detected_fonts=detected_fonts,
        layouts=layouts,
        sample_slides=sample_slides,
        icons=icons,
    )


# ==============================================================================
# OOXML THEME GENERATION & UPDATE
# ==============================================================================


def build_ooxml_theme_xml(
    *,
    name: str,
    dk1: str,
    lt1: str,
    dk2: str,
    lt2: str,
    accents: tuple[str, ...],
    major_font: str,
    minor_font: str,
) -> str:
    """Emit a valid OOXML `ppt/theme/theme1.xml` matching the active corporate Brand Kit or preset."""
    import html as html_mod

    def _esc(s: str) -> str:
        return html_mod.escape(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(s)), quote=True)

    pad_acc = list(accents) + ["2563EB", "0F172A", "059669", "D97706", "7C3AED", "0891B2"]
    a1, a2, a3, a4, a5, a6 = [normalize_hex(c) or "2563EB" for c in pad_acc[:6]]
    c_dk1 = normalize_hex(dk1) or "0F172A"
    c_lt1 = normalize_hex(lt1) or "FFFFFF"
    c_dk2 = normalize_hex(dk2) or a1
    c_lt2 = normalize_hex(lt2) or "F1F5F9"
    maj = _esc(major_font or "Calibri")
    minf = _esc(minor_font or "Calibri")
    tname = _esc(name or "CorporateTheme")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="{_NS_A}" name="{tname}">'
        "<a:themeElements>"
        f'<a:clrScheme name="{tname}">'
        f'<a:dk1><a:srgbClr val="{c_dk1}"/></a:dk1><a:lt1><a:srgbClr val="{c_lt1}"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="{c_dk2}"/></a:dk2><a:lt2><a:srgbClr val="{c_lt2}"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="{a1}"/></a:accent1><a:accent2><a:srgbClr val="{a2}"/></a:accent2>'
        f'<a:accent3><a:srgbClr val="{a3}"/></a:accent3><a:accent4><a:srgbClr val="{a4}"/></a:accent4>'
        f'<a:accent5><a:srgbClr val="{a5}"/></a:accent5><a:accent6><a:srgbClr val="{a6}"/></a:accent6>'
        f'<a:hlink><a:srgbClr val="{a1}"/></a:hlink><a:folHlink><a:srgbClr val="{c_dk2}"/></a:folHlink>'
        "</a:clrScheme>"
        f'<a:fontScheme name="{tname}">'
        f'<a:majorFont><a:latin typeface="{maj}"/><a:ea typeface=""/><a:cs typeface="{maj}"/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{minf}"/><a:ea typeface=""/><a:cs typeface="{minf}"/></a:minorFont>'
        "</a:fontScheme>"
        '<a:fmtScheme name="Corporate">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        "</a:fmtScheme>"
        "</a:themeElements>"
        "</a:theme>"
    )


def update_pptx_theme_part(
    parts: dict[str, bytes],
    *,
    colors: dict[str, str] | None = None,
    heading_font: str | None = None,
    body_font: str | None = None,
    theme_name: str | None = None,
) -> str:
    """Update `<a:clrScheme>` and `<a:fontScheme>` in the deck's primary `ppt/theme/theme*.xml`."""
    cat = inspect_pptx_template(parts)
    tpart = cat.theme_part or "ppt/theme/theme1.xml"
    if tpart not in parts:
        raise ValueError("presentation has no theme XML part to update")
    root = _parse_xml(parts[tpart])
    if theme_name:
        root.set("name", re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(theme_name)).strip()[:64] or "Theme")
    te = root.find(f"{{{_NS_A}}}themeElements")
    if te is None:
        raise ValueError("malformed theme XML: missing themeElements")

    if colors:
        cs = te.find(f"{{{_NS_A}}}clrScheme")
        if cs is not None:
            alias_map = {
                "primary": "dk2",
                "accent": "accent1",
                "background": "lt1",
                "bg": "lt1",
                "text": "dk1",
            }
            for raw_k, raw_v in colors.items():
                slot = alias_map.get(raw_k.strip().lower(), raw_k.strip())
                if slot not in _CLR_SCHEME_SLOTS:
                    continue
                hx = normalize_hex(raw_v)
                if not hx:
                    continue
                slot_el = cs.find(f"{{{_NS_A}}}{slot}")
                if slot_el is None:
                    slot_el = LET.SubElement(cs, f"{{{_NS_A}}}{slot}")
                for ch in list(slot_el):
                    slot_el.remove(ch)
                LET.SubElement(slot_el, f"{{{_NS_A}}}srgbClr", {"val": hx})

    if heading_font or body_font:
        fs = te.find(f"{{{_NS_A}}}fontScheme")
        if fs is not None:
            if heading_font:
                hf = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(heading_font)).strip()[:64]
                if hf:
                    mf = fs.find(f"{{{_NS_A}}}majorFont")
                    if mf is not None:
                        lat = mf.find(f"{{{_NS_A}}}latin")
                        if lat is None:
                            lat = LET.SubElement(mf, f"{{{_NS_A}}}latin")
                        lat.set("typeface", hf)
            if body_font:
                bf = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(body_font)).strip()[:64]
                if bf:
                    mnf = fs.find(f"{{{_NS_A}}}minorFont")
                    if mnf is not None:
                        lat = mnf.find(f"{{{_NS_A}}}latin")
                        if lat is None:
                            lat = LET.SubElement(mnf, f"{{{_NS_A}}}latin")
                        lat.set("typeface", bf)

    parts[tpart] = _to_xml_bytes(root)
    return tpart


# ==============================================================================
# CONTENT-TYPE & RELATIONSHIP HELPERS FOR TEMPLATE PACKAGES & CLONING
# ==============================================================================


def normalize_template_content_types(parts: dict[str, bytes]) -> None:
    """Convert `.potx` / `.potm` / `.pptm` / `.ppsx` main presentation ContentType to standard `.pptx`."""
    if "[Content_Types].xml" not in parts:
        return
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    changed = False
    for ov in ct_root.findall(f"{{{_NS_CT}}}Override"):
        ct_low = (ov.get("ContentType") or "").lower()
        if ct_low in _TEMPLATE_MAIN_CTS:
            ov.set("ContentType", _CT_PPTX_MAIN)
            changed = True
    if changed:
        parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def ensure_default_content_type(parts: dict[str, bytes], ext: str, content_type: str) -> None:
    if "[Content_Types].xml" not in parts:
        return
    ext_l = ext.lstrip(".").lower()
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    for el in ct_root.findall(f"{{{_NS_CT}}}Default"):
        if (el.get("Extension") or "").lower() == ext_l:
            return
    LET.SubElement(ct_root, f"{{{_NS_CT}}}Default", {"Extension": ext_l, "ContentType": content_type})
    parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def ensure_override_content_type(parts: dict[str, bytes], part_name: str, content_type: str) -> None:
    if "[Content_Types].xml" not in parts:
        return
    pn = part_name if part_name.startswith("/") else f"/{part_name}"
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    for el in ct_root.findall(f"{{{_NS_CT}}}Override"):
        if el.get("PartName") == pn:
            el.set("ContentType", content_type)
            parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)
            return
    LET.SubElement(ct_root, f"{{{_NS_CT}}}Override", {"PartName": pn, "ContentType": content_type})
    parts["[Content_Types].xml"] = _to_xml_bytes(ct_root)


def next_numbered_part(parts: dict[str, bytes], prefix: str, suffix: str) -> str:
    pat = re.compile(rf"^{re.escape(prefix)}(\d+){re.escape(suffix)}$", re.IGNORECASE)
    used = [int(m.group(1)) for k in parts if (m := pat.fullmatch(k))]
    return f"{prefix}{(max(used, default=0) + 1)}{suffix}"


def next_rel_id(rels_root: LET._Element) -> str:
    used = []
    for rel in rels_root.findall(f"{{{_NS_REL}}}Relationship"):
        rid = rel.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used.append(int(rid[3:]))
    return f"rId{(max(used, default=0) + 1)}"


def next_shape_id(slide_root: LET._Element) -> int:
    used = []
    for cnv in slide_root.findall(f".//{{{_NS_P}}}cNvPr"):
        v = cnv.get("id", "")
        if v.isdigit():
            used.append(int(v))
    return max(used, default=1) + 1


def _clone_part_tree(
    parts: dict[str, bytes],
    src_part: str,
    prefix: str,
    suffix: str,
    override_ct: str | None = None,
) -> str:
    """Clone a slide-owned sub-part (such as a chart XML and its colors/styles) to fresh part names."""
    dst_part = next_numbered_part(parts, prefix, suffix)
    parts[dst_part] = parts[src_part]
    if override_ct:
        ensure_override_content_type(parts, dst_part, override_ct)
    src_rels_path = _rel_path_for(src_part)
    if src_rels_path in parts:
        # Preserve chart sub-relationships (e.g. chartStyle/chartColorStyle/embeddings) safely
        src_rroot = _parse_xml(parts[src_rels_path])
        dst_rroot = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
        for rel in src_rroot.findall(f"{{{_NS_REL}}}Relationship"):
            tmode = (rel.get("TargetMode") or "").lower()
            tgt = rel.get("Target", "")
            rtype = rel.get("Type", "")
            rid = rel.get("Id", "")
            if tmode == "external":
                LET.SubElement(
                    dst_rroot,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": tgt, "TargetMode": "External"},
                )
                continue
            resolved = _resolve_target(src_part, tgt)
            if not resolved or resolved not in parts:
                continue
            # Clone chart style/color XML parts cleanly; share immutable resources otherwise
            if resolved.startswith("ppt/charts/") and resolved.endswith(".xml"):
                base_stem = re.sub(r"\d+\.xml$", "", resolved)
                sub_ct = None
                if "[Content_Types].xml" in parts:
                    for ov in _parse_xml(parts["[Content_Types].xml"]).findall(f"{{{_NS_CT}}}Override"):
                        if ov.get("PartName") == f"/{resolved}":
                            sub_ct = ov.get("ContentType")
                            break
                cloned_sub = next_numbered_part(parts, base_stem, ".xml")
                parts[cloned_sub] = parts[resolved]
                if sub_ct:
                    ensure_override_content_type(parts, cloned_sub, sub_ct)
                new_tgt = _rel_target_between(dst_part, cloned_sub)
            else:
                new_tgt = _rel_target_between(dst_part, resolved)
            LET.SubElement(
                dst_rroot,
                f"{{{_NS_REL}}}Relationship",
                {"Id": rid, "Type": rtype, "Target": new_tgt},
            )
        parts[_rel_path_for(dst_part)] = _to_xml_bytes(dst_rroot)
    return dst_part


def clone_pptx_slide(
    parts: dict[str, bytes],
    source_slide_part: str,
    *,
    insert_at: int | None = None,
    copy_notes: bool = True,
    preserve_slide_links: bool = False,
) -> tuple[str, str]:
    """Deeply clone `source_slide_part` into a new slide part registered in `presentation.xml`.

    - Shares immutable slideLayout, media, and safe external hyperlinks cleanly.
    - Clones `notesSlide` (if `copy_notes=True`) and `chart` parts into unique targets so slides never collide.
    - Drops internal `.../slide` links during template-backed creation (`preserve_slide_links=False`, H2) where
      sample slides are pruned, and preserves valid targets during in-place `duplicate_slide` (L4).
    - Never duplicates `comments` relationships across slides.
    Returns `(new_slide_part, new_presentation_rid)`.
    """
    if source_slide_part not in parts:
        raise ValueError(f"source slide part not found: {source_slide_part}")
    new_slide_part = next_numbered_part(parts, "ppt/slides/slide", ".xml")
    parts[new_slide_part] = parts[source_slide_part]
    ensure_override_content_type(parts, new_slide_part, _CT_SLIDE)

    src_rels_path = _rel_path_for(source_slide_part)
    new_rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    dropped_rids: set[str] = set()
    if src_rels_path in parts:
        src_rroot = _parse_xml(parts[src_rels_path])
        for rel in src_rroot.findall(f"{{{_NS_REL}}}Relationship"):
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "")
            tgt = rel.get("Target", "")
            tmode = (rel.get("TargetMode") or "").lower()
            if not rid or not rtype or not tgt:
                continue
            if rtype == _REL_COMMENTS or rtype.lower().endswith("/comments"):
                dropped_rids.add(rid)
                continue
            if (rtype == _REL_SLIDE or rtype.lower().endswith("/slide")) and not preserve_slide_links:
                # H2: Never copy internal slide-to-slide links that would dangle when sample slides are pruned
                dropped_rids.add(rid)
                continue
            if tmode == "external":
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": tgt, "TargetMode": "External"},
                )
                continue
            resolved = _resolve_part_key(parts, source_slide_part, tgt)
            if not resolved:
                dropped_rids.add(rid)
                continue
            if rtype == _REL_NOTES_SLIDE:
                if not copy_notes:
                    dropped_rids.add(rid)
                    continue
                new_notes = next_numbered_part(parts, "ppt/notesSlides/notesSlide", ".xml")
                parts[new_notes] = parts[resolved]
                ensure_override_content_type(parts, new_notes, _CT_NOTES_SLIDE)
                # Wire new notesSlide's rels to point back to `new_slide_part` and existing notesMaster
                old_nr_path = _rel_path_for(resolved)
                n_rels = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
                if old_nr_path in parts:
                    for nrel in _parse_xml(parts[old_nr_path]).findall(f"{{{_NS_REL}}}Relationship"):
                        n_rid = nrel.get("Id", "")
                        n_type = nrel.get("Type", "")
                        n_tgt = nrel.get("Target", "")
                        if n_type == _REL_SLIDE:
                            n_tgt = _rel_target_between(new_notes, new_slide_part)
                        elif (nrel.get("TargetMode") or "").lower() != "external":
                            n_res = _resolve_target(resolved, n_tgt)
                            if n_res:
                                n_tgt = _rel_target_between(new_notes, n_res)
                        attrs = {"Id": n_rid, "Type": n_type, "Target": n_tgt}
                        if (nrel.get("TargetMode") or "").lower() == "external":
                            attrs["TargetMode"] = "External"
                        LET.SubElement(n_rels, f"{{{_NS_REL}}}Relationship", attrs)
                else:
                    LET.SubElement(
                        n_rels,
                        f"{{{_NS_REL}}}Relationship",
                        {"Id": "rId1", "Type": _REL_SLIDE, "Target": _rel_target_between(new_notes, new_slide_part)},
                    )
                parts[_rel_path_for(new_notes)] = _to_xml_bytes(n_rels)
                new_tgt = _rel_target_between(new_slide_part, new_notes)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
            elif rtype == _REL_CHART:
                cloned_chart = _clone_part_tree(parts, resolved, "ppt/charts/chart", ".xml", _CT_CHART)
                new_tgt = _rel_target_between(new_slide_part, cloned_chart)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
            else:
                # Shared slideLayout, media, diagrams, etc.
                new_tgt = _rel_target_between(new_slide_part, resolved)
                LET.SubElement(
                    new_rels_root,
                    f"{{{_NS_REL}}}Relationship",
                    {"Id": rid, "Type": rtype, "Target": new_tgt},
                )
    parts[_rel_path_for(new_slide_part)] = _to_xml_bytes(new_rels_root)
    if dropped_rids:
        s_root = _parse_xml(parts[new_slide_part])
        s_changed = False
        for el in list(s_root.iter()):
            if any(av in dropped_rids and "relationships" in ak.lower() for ak, av in el.attrib.items()):
                par = el.getparent()
                if par is not None:
                    par.remove(el)
                    s_changed = True
        if s_changed:
            parts[new_slide_part] = _to_xml_bytes(s_root)

    # Register relationship in ppt/_rels/presentation.xml.rels
    pres_rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    new_rid = next_rel_id(pres_rels_root)
    LET.SubElement(
        pres_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_SLIDE, "Target": _rel_target_between("ppt/presentation.xml", new_slide_part)},
    )
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(pres_rels_root)

    # Insert <p:sldId> into ppt/presentation.xml
    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is None:
        sld_lst = LET.Element(f"{{{_NS_P}}}sldIdLst")
        sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
        if sld_sz is not None:
            pres_root.insert(pres_root.index(sld_sz), sld_lst)
        else:
            pres_root.append(sld_lst)
    existing_sids = [
        int(el.get("id", "0"))
        for el in sld_lst.findall(f"{{{_NS_P}}}sldId")
        if str(el.get("id", "")).isdigit()
    ]
    next_sid = max(existing_sids, default=255) + 1
    new_sid_el = LET.Element(f"{{{_NS_P}}}sldId", {"id": str(next_sid), f"{{{_NS_OREL}}}id": new_rid})
    if insert_at is not None:
        sld_lst.insert(max(0, min(int(insert_at), len(sld_lst))), new_sid_el)
    else:
        sld_lst.append(new_sid_el)
    # Drop stale PowerPoint 2010+ <p14:sectionLst> and its enclosing <p:ext> cleanly
    _remove_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return new_slide_part, new_rid


def register_new_slide(
    parts: dict[str, bytes],
    slide_xml: bytes,
    *,
    layout_part: str,
    extra_rels: list[tuple[str, str, str]] | None = None,
    insert_at: int | None = None,
) -> tuple[str, str]:
    """Add a newly rendered slide XML into `parts`, wired to `layout_part` and `extra_rels` (`(rid, rtype, target_part)`)."""
    new_slide_part = next_numbered_part(parts, "ppt/slides/slide", ".xml")
    parts[new_slide_part] = slide_xml
    ensure_override_content_type(parts, new_slide_part, _CT_SLIDE)

    rels_root = LET.Element(f"{{{_NS_REL}}}Relationships", nsmap={None: _NS_REL})
    LET.SubElement(
        rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": "rId1", "Type": _REL_SLIDE_LAYOUT, "Target": _rel_target_between(new_slide_part, layout_part)},
    )
    for rid, rtype, target_part in extra_rels or []:
        tgt = target_part if target_part.startswith("../") else _rel_target_between(new_slide_part, target_part)
        LET.SubElement(rels_root, f"{{{_NS_REL}}}Relationship", {"Id": rid, "Type": rtype, "Target": tgt})
    parts[_rel_path_for(new_slide_part)] = _to_xml_bytes(rels_root)

    pres_rels_root = _parse_xml(parts["ppt/_rels/presentation.xml.rels"])
    new_rid = next_rel_id(pres_rels_root)
    LET.SubElement(
        pres_rels_root,
        f"{{{_NS_REL}}}Relationship",
        {"Id": new_rid, "Type": _REL_SLIDE, "Target": _rel_target_between("ppt/presentation.xml", new_slide_part)},
    )
    parts["ppt/_rels/presentation.xml.rels"] = _to_xml_bytes(pres_rels_root)

    pres_root = _parse_xml(parts["ppt/presentation.xml"])
    sld_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_lst is None:
        sld_lst = LET.Element(f"{{{_NS_P}}}sldIdLst")
        # OOXML schema order: sldMasterIdLst -> notesMasterIdLst -> handoutMasterIdLst -> sldIdLst -> sldSz
        sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
        if sld_sz is not None:
            pres_root.insert(pres_root.index(sld_sz), sld_lst)
        else:
            pres_root.append(sld_lst)
    existing_sids = [
        int(el.get("id", "0"))
        for el in sld_lst.findall(f"{{{_NS_P}}}sldId")
        if str(el.get("id", "")).isdigit()
    ]
    next_sid = max(existing_sids, default=255) + 1
    new_sid_el = LET.Element(f"{{{_NS_P}}}sldId", {"id": str(next_sid), f"{{{_NS_OREL}}}id": new_rid})
    if insert_at is not None:
        sld_lst.insert(max(0, min(int(insert_at), len(sld_lst))), new_sid_el)
    else:
        sld_lst.append(new_sid_el)
    _remove_section_lst(pres_root)
    parts["ppt/presentation.xml"] = _to_xml_bytes(pres_root)
    return new_slide_part, new_rid


# ==============================================================================
# ACCESSIBLE CORPORATE ICON HARVESTING & LOSSLESS CLONING
# ==============================================================================

_ICON_MIN_EMU = 137_160       # ~0.15 in
_ICON_MAX_EMU = 2_286_000     # ~2.50 in
_MAX_HARVESTED_ICONS = 200
_DISALLOWED_ICON_LOCAL_TAGS = frozenset(
    {
        "AlternateContent",
        "graphicFrame",
        "oleObj",
        "chart",
        "videoFile",
        "audioFile",
        "wavAudioFile",
        "quickTimeFile",
        "control",
        "contentPart",
    }
)
_SCRUB_ICON_LOCAL_TAGS = frozenset(
    {
        "hlinkClick",
        "hlinkHover",
        "hlinkMouseOver",
        "custDataLst",
        "tags",
        "imgProps",
        "imgLayer",
    }
)
_ICON_SHEET_KEYWORDS = (
    "icon",
    "icons",
    "pictogram",
    "pictograms",
    "symbol",
    "symbols",
    "glyph",
    "glyphs",
    "visual library",
    "asset library",
    "brand assets",
    "graphics library",
)
_GENERIC_SHAPE_NAME_RE = re.compile(
    r"^(?:picture|image|graphic|group|shape|rectangle|oval|ellipse|line|connector|freeform|"
    r"text ?box|title|subtitle|content|placeholder|slide number|footer|date|object|chart|table|"
    r"diagram|straight connector|rounded rectangle|right arrow|left arrow|up arrow|down arrow|"
    r"callout|frame|graphicframe|isosceles triangle|isoceles triangle|parallelogram|chevron|"
    r"google shape|slide)\s*[\d#:_-]*$",
    re.IGNORECASE,
)
_TRIVIAL_PRST_GEOMS = frozenset({"rect", "roundRect", "line", "straightConnector1", "accentBorderCallout1"})
_SAFE_ICON_MEDIA_EXTS = frozenset({".svg", ".png", ".jpg", ".jpeg", ".gif"})
_ICON_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_ICON_WS_RE = re.compile(r"[\r\n\t]+")
_ICON_STOPWORDS = frozenset(
    {"icon", "icons", "pictogram", "symbol", "shape", "graphic", "image", "picture", "the", "a", "an", "of", "for", "with", "and", "or", "in", "on", "to"}
)


def _clean_icon_text(raw: str | None, max_len: int) -> str:
    if not raw:
        return ""
    s = _ICON_CTRL_RE.sub("", str(raw))
    s = _ICON_WS_RE.sub(" ", s)
    s = re.sub(r" {2,}", " ", s).strip()
    return s[:max_len]


def _slugify_icon(raw: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")
    return s[:48] or "corp_icon"


def _icon_tokens(raw: str) -> list[str]:
    toks = [t for t in re.findall(r"[a-z0-9]+", raw.lower()) if len(t) >= 2 and t not in _ICON_STOPWORDS]
    return list(dict.fromkeys(toks))


def _is_meaningful_name(name: str) -> bool:
    n = _clean_icon_text(name, 80)
    if len(n) < 2:
        return False
    return _GENERIC_SHAPE_NAME_RE.fullmatch(n) is None


def _el_cnvpr(el: LET._Element) -> LET._Element | None:
    tag = el.tag.rsplit("}", 1)[-1]
    if tag == "sp":
        return el.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}cNvPr")
    if tag == "grpSp":
        return el.find(f"{{{_NS_P}}}nvGrpSpPr/{{{_NS_P}}}cNvPr")
    if tag == "pic":
        return el.find(f"{{{_NS_P}}}nvPicPr/{{{_NS_P}}}cNvPr")
    return None


def _el_xfrm_box(el: LET._Element) -> tuple[int, int, int, int] | None:
    tag = el.tag.rsplit("}", 1)[-1]
    pr = el.find(f"{{{_NS_P}}}grpSpPr") if tag == "grpSp" else el.find(f"{{{_NS_P}}}spPr")
    if pr is None:
        return None
    xfrm = pr.find(f"{{{_NS_A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        x = int(off.get("x", "0"))
        y = int(off.get("y", "0"))
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
    except (TypeError, ValueError):
        return None
    if cx <= 0 or cy <= 0:
        return None
    return (x, y, cx, cy)


def _el_plain_text(el: LET._Element) -> str:
    pieces = [(t.text or "") for t in el.findall(f".//{{{_NS_A}}}t") if t.text]
    return _clean_icon_text(" ".join(pieces), 120)


def _el_has_placeholder(el: LET._Element) -> bool:
    return el.find(f".//{{{_NS_P}}}ph") is not None


def _el_has_disallowed_icon_xml(el: LET._Element) -> bool:
    """Reject icon elements containing mc:AlternateContent, graphicFrame/chart, OLE, media, or ActiveX controls (M5)."""
    for node in el.iter():
        if not isinstance(node.tag, str):
            continue
        if node.tag.rsplit("}", 1)[-1] in _DISALLOWED_ICON_LOCAL_TAGS:
            return True
    return False


def _el_icon_media_safe(
    el: LET._Element,
    parts: dict[str, bytes],
    slide_part: str,
    src_rels: dict[str, tuple[str, str, str]],
) -> bool:
    """Validate at harvest time that every picture/blip inside an icon resolves to a safe, bounded media part (M6)."""
    r_embed_attr = f"{{{_NS_OREL}}}embed"
    r_link_attr = f"{{{_NS_OREL}}}link"
    pic_nodes = [el] if el.tag.rsplit("}", 1)[-1] == "pic" else list(el.findall(f".//{{{_NS_P}}}pic"))
    for pnode in pic_nodes:
        bf = pnode.find(f"{{{_NS_P}}}blipFill")
        blip = bf.find(f"{{{_NS_A}}}blip") if bf is not None else None
        if blip is None or not (blip.get(r_embed_attr) or "").strip() or (blip.get(r_link_attr) or "").strip():
            return False
    for node in el.iter():
        if not isinstance(node.tag, str):
            continue
        local = node.tag.rsplit("}", 1)[-1]
        if local not in ("blip", "svgBlip"):
            continue
        if (node.get(r_link_attr) or "").strip():
            return False
        rid = (node.get(r_embed_attr) or "").strip()
        if not rid:
            return False
        rel_info = src_rels.get(rid)
        if not rel_info or rel_info[2] == "external":
            return False
        src_media = _resolve_media_part_case_insensitive(parts, slide_part, rel_info[1])
        if not src_media or src_media not in parts:
            return False
        ext = posixpath.splitext(src_media)[1].lower()
        if ext not in _SAFE_ICON_MEDIA_EXTS:
            return False
        mbytes = parts[src_media]
        if not mbytes or len(mbytes) > MAX_IMAGE_BYTES:
            return False
    return True


def _extract_slide_heading(sroot: LET._Element) -> str:
    sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return ""
    for sp in sp_tree.findall(f"{{{_NS_P}}}sp"):
        ph = sp.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}nvPr/{{{_NS_P}}}ph")
        if ph is not None and (ph.get("type") or "").lower() in ("title", "ctrtitle"):
            txt = _el_plain_text(sp)
            if txt:
                return txt[:64]
    # Fallback: top-most text shape on the slide
    best: tuple[int, str] | None = None
    for sp in sp_tree.findall(f"{{{_NS_P}}}sp"):
        txt = _el_plain_text(sp)
        if not txt or len(txt) < 2:
            continue
        box = _el_xfrm_box(sp)
        y = box[1] if box else 9_999_999
        if best is None or y < best[0]:
            best = (y, txt[:64])
    return best[1] if best else ""


def harvest_pptx_icons(
    parts: dict[str, bytes],
    ordered_slides: list[str],
    slide_w: int,
    slide_h: int,
) -> tuple[list[HarvestedIcon], dict[int, int]]:
    """Scan a corporate `.pptx`/`.potx` slide pack for accessibility-labeled icons and icon-library slides.

    Discovers:
    1. `<p:pic>` SVG (`<asvg:svgBlip>`) or raster icons carrying accessibility `descr`/`title`/meaningful `name`
       (or paired with captions on an icon-sheet slide).
    2. `<p:grpSp>` grouped DrawingML vector icons (very common in corporate slide packs).
    3. `<p:sp>` native DrawingML vector icons (`<a:custGeom>` or non-trivial `<a:prstGeom>`).

    Returns `(harvested_icons, icon_sheet_counts_by_slide_index)`.
    """
    harvested: list[HarvestedIcon] = []
    icon_sheet_counts: dict[int, int] = {}
    used_ids: set[str] = set()
    max_w = min(_ICON_MAX_EMU, int(slide_w * 0.32))
    max_h = min(_ICON_MAX_EMU, int(slide_h * 0.35))

    for s_idx, spath in enumerate(ordered_slides[:120]):
        if len(harvested) >= _MAX_HARVESTED_ICONS:
            break
        raw_slide = parts.get(spath)
        if not raw_slide:
            continue
        try:
            sroot = _parse_xml(raw_slide)
        except Exception:  # noqa: BLE001, S112
            continue
        sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is None:
            continue

        slide_heading = _extract_slide_heading(sroot)
        heading_low = slide_heading.lower()
        title_hints_icons = any(kw in heading_low for kw in _ICON_SHEET_KEYWORDS)
        slide_rels = _rel_map_for_slide(parts, spath)

        # Pass 1: collect icon candidates and small caption text boxes on this slide
        candidates: list[dict[str, Any]] = []
        captions: list[tuple[int, int, int, int, str]] = []  # (x, y, cx, cy, text)

        for child_ord, child in enumerate(sp_tree):
            tag = child.tag.rsplit("}", 1)[-1]
            if tag not in ("sp", "grpSp", "pic"):
                continue
            if _el_has_placeholder(child):
                continue
            box = _el_xfrm_box(child)
            if box is None:
                continue
            x, y, cx, cy = box
            cnv = _el_cnvpr(child)
            if cnv is None:
                continue
            sid = (cnv.get("id") or "").strip()
            if not sid:
                continue

            # Small standalone text box -> potential caption on an icon-sheet slide
            if tag == "sp":
                txt = _el_plain_text(child)
                sp_pr = child.find(f"{{{_NS_P}}}spPr")
                has_cust = sp_pr is not None and sp_pr.find(f"{{{_NS_A}}}custGeom") is not None
                prst_el = sp_pr.find(f"{{{_NS_A}}}prstGeom") if sp_pr is not None else None
                prst = (prst_el.get("prst") or "") if prst_el is not None else ""
                if txt and not has_cust and (not prst or prst in _TRIVIAL_PRST_GEOMS):
                    if 2 <= len(txt) <= 64 and cy <= 680_000 and cx <= int(slide_w * 0.35):
                        captions.append((x, y, cx, cy, txt))
                    continue

            # Size & aspect-ratio check for icons
            if not (_ICON_MIN_EMU <= cx <= max_w and _ICON_MIN_EMU <= cy <= max_h):
                continue
            aspect = cx / float(cy)
            if not (0.35 <= aspect <= 2.85):
                continue

            # M5 / M6: reject icons containing unsafe/unclonable elements or unsupported media (EMF/WMF/TIFF/external)
            if _el_has_disallowed_icon_xml(child):
                continue
            if not _el_icon_media_safe(child, parts, spath, slide_rels):
                continue

            descr = _clean_icon_text(cnv.get("descr"), 200)
            title_attr = _clean_icon_text(cnv.get("title"), 80)
            raw_name = _clean_icon_text(cnv.get("name"), 80)
            meaningful_name = raw_name if _is_meaningful_name(raw_name) else ""

            kind: str | None = None
            if tag == "pic":
                bf = child.find(f"{{{_NS_P}}}blipFill")
                blip = bf.find(f"{{{_NS_A}}}blip") if bf is not None else None
                if blip is None or not (blip.get(f"{{{_NS_OREL}}}embed") or "").strip():
                    continue
                has_svg = blip.find(f".//{{{_NS_ASVG}}}svgBlip") is not None
                kind = "svg_picture" if has_svg else "raster_picture"
            elif tag == "grpSp":
                # Must contain at least one vector shape or embedded picture
                has_visual = (
                    child.find(f".//{{{_NS_A}}}custGeom") is not None
                    or child.find(f".//{{{_NS_A}}}prstGeom") is not None
                    or child.find(f".//{{{_NS_P}}}pic") is not None
                )
                if not has_visual:
                    continue
                kind = "vector_group"
                # Aggregate accessibility attributes from direct/nested children when group cNvPr is blank/generic
                if not descr and not title_attr and not meaningful_name:
                    for sub_cnv in child.findall(f".//{{{_NS_P}}}cNvPr"):
                        if sub_cnv is cnv:
                            continue
                        sd = _clean_icon_text(sub_cnv.get("descr"), 200)
                        st = _clean_icon_text(sub_cnv.get("title"), 80)
                        sn = _clean_icon_text(sub_cnv.get("name"), 80)
                        if sd and not descr:
                            descr = sd
                        if st and not title_attr:
                            title_attr = st
                        if _is_meaningful_name(sn) and not meaningful_name:
                            meaningful_name = sn
                        if descr or title_attr:
                            break
                # Check if a small label text sits inside the group itself (e.g. icon + text grouped)
                grp_txt = _el_plain_text(child)
                if grp_txt and 2 <= len(grp_txt) <= 48 and not title_attr and not meaningful_name:
                    meaningful_name = grp_txt
            else:  # tag == "sp"
                sp_pr = child.find(f"{{{_NS_P}}}spPr")
                has_cust = sp_pr is not None and sp_pr.find(f"{{{_NS_A}}}custGeom") is not None
                prst_el = sp_pr.find(f"{{{_NS_A}}}prstGeom") if sp_pr is not None else None
                prst = (prst_el.get("prst") or "") if prst_el is not None else ""
                if not has_cust and (not prst or (prst in _TRIVIAL_PRST_GEOMS and not descr and not title_attr)):
                    continue
                txt = _el_plain_text(child)
                if len(txt) > 3:
                    continue
                kind = "vector_shape"

            candidates.append(
                {
                    "sid": sid,
                    "ordinal": child_ord,
                    "kind": kind,
                    "box": box,
                    "aspect": aspect,
                    "descr": descr,
                    "title": title_attr,
                    "name": meaningful_name,
                }
            )

        if not candidates:
            continue

        has_long_prose = any(
            len(_el_plain_text(sp)) > 80
            for sp in sp_tree.findall(f"{{{_NS_P}}}sp")
        )
        is_icon_sheet = (title_hints_icons and len(candidates) >= 2) or (len(candidates) >= 6 and not has_long_prose)

        # Pass 2: on icon-sheet slides, pair nearest below caption text box with each icon
        used_captions: set[int] = set()
        if is_icon_sheet and captions:
            # Sort icons top-to-bottom, left-to-right for deterministic caption matching
            candidates.sort(key=lambda c: (c["box"][1] // 200_000, c["box"][0]))
            for cand in candidates:
                ix, iy, icx, icy = cand["box"]
                icx_mid = ix + icx / 2.0
                ibot = iy + icy
                best_ci: int | None = None
                best_dist = float("inf")
                for ci, (cx0, cy0, ccx, ccy, ctxt) in enumerate(captions):
                    if ci in used_captions:
                        continue
                    ccx_mid = cx0 + ccx / 2.0
                    dx = abs(ccx_mid - icx_mid)
                    dy = cy0 - ibot
                    if dx <= max(icx * 1.15, ccx * 0.65, 550_000) and -150_000 <= dy <= 680_000:
                        dist = dx + max(0.0, dy) * 1.5
                        if dist < best_dist:
                            best_dist = dist
                            best_ci = ci
                if best_ci is not None:
                    used_captions.add(best_ci)
                    cand["caption"] = captions[best_ci][4]

        slide_harvested = 0
        for cand in candidates:
            if len(harvested) >= _MAX_HARVESTED_ICONS:
                break
            descr = cand["descr"]
            title_attr = cand["title"]
            name_attr = cand["name"]
            caption = cand.get("caption", "")

            # Determine best human-readable label & full alt_text
            label = title_attr or caption or name_attr or (descr[:64] if descr else "")
            if not label:
                continue
            alt_text = descr or (f"{title_attr}: {caption}" if title_attr and caption and title_attr.lower() != caption.lower() else label)
            # Clean redundant prefix like "Icon - " or "ic_" for cleaner slug/label
            clean_lbl = re.sub(r"^(?:icon\s*[-:_]\s*|ic_)", "", label, flags=re.IGNORECASE).strip() or label
            base_slug = _slugify_icon(clean_lbl)
            icon_id = base_slug
            suffix = 2
            while icon_id in used_ids:
                icon_id = f"{base_slug[:42]}_{suffix}"
                suffix += 1
            used_ids.add(icon_id)

            cat = slide_heading if is_icon_sheet else ""
            tags = tuple(_icon_tokens(f"{clean_lbl} {alt_text}")[:10])
            _, _, cx, cy = cand["box"]
            harvested.append(
                HarvestedIcon(
                    icon_id=icon_id,
                    label=clean_lbl[:80],
                    alt_text=alt_text[:200],
                    category=cat[:64],
                    kind=cand["kind"],
                    slide_index=s_idx,
                    slide_part=spath,
                    shape_id=cand["sid"],
                    width_emu=cx,
                    height_emu=cy,
                    aspect_ratio=cand["aspect"],
                    tags=tags,
                    shape_ordinal=int(cand["ordinal"]),
                )
            )
            slide_harvested += 1

        if is_icon_sheet and slide_harvested >= 2:
            icon_sheet_counts[s_idx] = slide_harvested

    return harvested, icon_sheet_counts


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

    # 1. Exact ID or exact label match
    for ic in icons:
        if ic.icon_id.lower() == low or ic.icon_id == slug_q:
            return ic
    for ic in icons:
        if ic.label.lower() == low:
            return ic

    # M7: If the caller requested a standard built-in icon name/alias (without `pack:`/`corp:` prefix),
    # do NOT fuzzy-match it onto an incidental shape from a non-icon-sheet slide (e.g. "target" -> "Target Market").
    # Icons harvested from a dedicated Icon Library sheet (non-empty `category`) remain eligible for semantic matching.
    is_builtin_query = (
        low in _BUILTIN_ICON_CATALOG
        or low in _BUILTIN_ICON_ALIASES
        or slug_q in _BUILTIN_ICON_CATALOG
        or slug_q in _BUILTIN_ICON_ALIASES
    )

    # 2. Token scoring across label, tags, alt_text, and category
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
            if qt in lbl_toks or any(lt.startswith(qt) or (len(lt) >= 4 and qt.startswith(lt)) for lt in lbl_toks):
                hits += 1
                score += 3.0
            elif qt in tag_toks or any(tt.startswith(qt) or (len(tt) >= 4 and qt.startswith(tt)) for tt in tag_toks):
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
        # Require strong precision: all tokens for 1-2 word queries (or >=60% for longer queries)
        min_hits = len(q_toks) if len(q_toks) <= 2 and not explicit_pack else max(1, (len(q_toks) * 3 + 4) // 5)
        if hits < min_hits:
            continue
        # Bonus for exact label word count match (prefer concise specific icons over broad descriptions)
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
    dicts = [ic.to_dict() if isinstance(ic, HarvestedIcon) else dict(ic) for ic in icons if isinstance(ic, (HarvestedIcon, dict))]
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


def _rel_map_for_slide(parts: dict[str, bytes], slide_part: str) -> dict[str, tuple[str, str, str]]:
    """Return `{rId: (type, target, target_mode)}` for `slide_part`."""
    rpath = _rel_path_for(slide_part)
    if rpath not in parts:
        return {}
    out: dict[str, tuple[str, str, str]] = {}
    try:
        for rel in _parse_xml(parts[rpath]).findall(f"{{{_NS_REL}}}Relationship"):
            rid = (rel.get("Id") or "").strip()
            rtype = (rel.get("Type") or "").strip()
            tgt = (rel.get("Target") or "").strip()
            tmode = (rel.get("TargetMode") or "").strip().lower()
            if rid:
                out[rid] = (rtype, tgt, tmode)
    except Exception:  # noqa: BLE001
        return {}
    return out


def _resolve_media_part_case_insensitive(parts: dict[str, bytes], owner_part: str, target: str) -> str | None:
    resolved = _resolve_part_key(parts, owner_part, target)
    if resolved and resolved in parts:
        return resolved
    # Fallback: try raw target without unquoting or case-insensitive lookup
    lower_map = {k.lower(): k for k in parts}
    cand_raw = posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target.split("#", 1)[0])).lstrip("/")
    if cand_raw in parts:
        return cand_raw
    return lower_map.get(cand_raw.lower())


def clone_harvested_icon_xml(
    src_parts: dict[str, bytes],
    icon: HarvestedIcon,
    *,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    next_shape_id_fn: Callable[[], int],
    next_rel_id_fn: Callable[[], str],
    media_out: list[tuple[str, bytes]],
    media_counter: list[int],
    media_cache: dict[str, str],
) -> tuple[str, list[tuple[str, str]]] | None:
    """Losslessly clone a harvested corporate icon (`<p:sp>`, `<p:grpSp>`, or `<p:pic>` including SVG blips)
    from `src_parts` into a target bounding box `(x_emu, y_emu, w_emu, h_emu)`.

    - Scales proportionally centered inside `(x_emu, y_emu, w_emu, h_emu)` (for `<p:grpSp>`, updates outer
      `<a:xfrm>` while preserving `<a:chOff>`/`<a:chExt>` so nested vector shapes scale cleanly).
    - Assigns fresh unique `cNvPr/@id` recursively across all shapes.
    - Re-wires all embedded media (`a:blip/@r:embed` and `asvg:svgBlip/@r:embed`) with SHA-256 deduplication.
    - Scrubs hyperlinks and any unmapped `r:*` references so zero dangling relationships are introduced.
    - Preserves accessibility `descr` and `title` attributes.

    Returns `(xml_fragment_str, [(new_rid, "../media/...")])` or `None` if source element/media is unusable.
    """
    raw_slide = src_parts.get(icon.slide_part)
    if not raw_slide:
        return None
    try:
        sroot = _parse_xml(raw_slide)
    except Exception:  # noqa: BLE001
        return None
    sp_tree = sroot.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return None

    # Match by (shape_ordinal, shape_id) first so duplicate shape IDs never clone the wrong icon (M5).
    target_el: LET._Element | None = None
    if 0 <= icon.shape_ordinal < len(sp_tree):
        cand_el = sp_tree[icon.shape_ordinal]
        cand_cnv = _el_cnvpr(cand_el)
        if cand_cnv is not None and (cand_cnv.get("id") or "").strip() == icon.shape_id:
            target_el = cand_el
    if target_el is None:
        for child in sp_tree:
            cnv = _el_cnvpr(child)
            if cnv is not None and (cnv.get("id") or "").strip() == icon.shape_id:
                target_el = child
                break
    if target_el is None or _el_has_disallowed_icon_xml(target_el):
        return None

    cloned = copy.deepcopy(target_el)
    src_rels = _rel_map_for_slide(src_parts, icon.slide_part)
    added_rels: list[tuple[str, str]] = []
    rid_remap: dict[str, str] = {}

    # 1. Scrub hyperlinks, custDataLst/tags, a14:imgProps/imgLayer; re-wire embedded media blips (M5)
    r_embed_attr = f"{{{_NS_OREL}}}embed"
    r_link_attr = f"{{{_NS_OREL}}}link"
    for el in list(cloned.iter()):
        if not isinstance(el.tag, str) or el.getparent() is None and el is not cloned:
            continue
        local = el.tag.rsplit("}", 1)[-1]
        if local in _SCRUB_ICON_LOCAL_TAGS:
            par = el.getparent()
            if par is not None:
                par.remove(el)
            continue
        if r_link_attr in el.attrib:
            del el.attrib[r_link_attr]
        if local in ("blip", "svgBlip"):
            old_rid = (el.attrib.get(r_embed_attr) or "").strip()
            if not old_rid:
                return None
            if old_rid in rid_remap:
                el.attrib[r_embed_attr] = rid_remap[old_rid]
                continue
            rel_info = src_rels.get(old_rid)
            if not rel_info or rel_info[2] == "external":
                return None
            src_media = _resolve_media_part_case_insensitive(src_parts, icon.slide_part, rel_info[1])
            if not src_media or src_media not in src_parts:
                return None
            ext = posixpath.splitext(src_media)[1].lower()
            if ext not in _SAFE_ICON_MEDIA_EXTS:
                return None
            mbytes = src_parts[src_media]
            if not mbytes or len(mbytes) > MAX_IMAGE_BYTES:
                return None
            digest = hashlib.sha256(mbytes).hexdigest()
            if digest in media_cache:
                dst_media = media_cache[digest]
            else:
                media_counter[0] += 1
                dst_media = f"ppt/media/corp_icon_{media_counter[0]}{ext}"
                media_cache[digest] = dst_media
                media_out.append((dst_media, mbytes))
            new_rid = next_rel_id_fn()
            rid_remap[old_rid] = new_rid
            el.attrib[r_embed_attr] = new_rid
            added_rels.append((new_rid, f"../media/{posixpath.basename(dst_media)}"))

    # 2. Scrub any remaining unmapped relationship attributes and drop non-svgBlip/empty ext wrappers (M5)
    valid_new_rids = set(rid_remap.values())
    for el in list(cloned.iter()):
        if not isinstance(el.tag, str):
            continue
        for ak, av in list(el.attrib.items()):
            if "relationships" in ak.lower() and av not in valid_new_rids:
                del el.attrib[ak]
    # Remove any <a:ext>/<p:ext> inside an <extLst> that does not carry a valid remapped <asvg:svgBlip>,
    # and prune empty extLst containers (never touch <a:xfrm>/<a:ext> geometry extents!).
    for ext_el in list(cloned.iter()):
        if not isinstance(ext_el.tag, str):
            continue
        par = ext_el.getparent()
        if (
            par is not None
            and isinstance(par.tag, str)
            and par.tag.rsplit("}", 1)[-1] == "extLst"
            and ext_el.tag.rsplit("}", 1)[-1] == "ext"
            and ext_el.find(f".//{{{_NS_ASVG}}}svgBlip") is None
        ):
            par.remove(ext_el)
    for ext_lst in list(cloned.iter()):
        if not isinstance(ext_lst.tag, str):
            continue
        if ext_lst.tag.rsplit("}", 1)[-1] == "extLst" and len(ext_lst) == 0:
            par = ext_lst.getparent()
            if par is not None:
                par.remove(ext_lst)

    # 3. Assign fresh unique shape IDs recursively & preserve accessibility alt-text on root cNvPr
    root_cnv = _el_cnvpr(cloned)
    for cnv in cloned.findall(f".//{{{_NS_P}}}cNvPr"):
        cnv.set("id", str(next_shape_id_fn()))
    if root_cnv is not None:
        if icon.alt_text and not (root_cnv.get("descr") or "").strip():
            root_cnv.set("descr", icon.alt_text)
        if icon.label and not (root_cnv.get("title") or "").strip():
            root_cnv.set("title", icon.label)

    # 4. Proportionally fit root bounding box centered inside (x_emu, y_emu, w_emu, h_emu)
    src_w = max(1, icon.width_emu)
    src_h = max(1, icon.height_emu)
    scale = min(w_emu / float(src_w), h_emu / float(src_h))
    fit_w = max(1, round(src_w * scale))
    fit_h = max(1, round(src_h * scale))
    fit_x = x_emu + (w_emu - fit_w) // 2
    fit_y = y_emu + (h_emu - fit_h) // 2

    tag = cloned.tag.rsplit("}", 1)[-1]
    pr = cloned.find(f"{{{_NS_P}}}grpSpPr") if tag == "grpSp" else cloned.find(f"{{{_NS_P}}}spPr")
    if pr is None:
        return None
    xfrm = pr.find(f"{{{_NS_A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return None
    off.set("x", str(fit_x))
    off.set("y", str(fit_y))
    ext.set("cx", str(fit_w))
    ext.set("cy", str(fit_h))

    # Strip any XML declaration and emit clean fragment string
    xml_str = LET.tostring(cloned, encoding="unicode")
    return xml_str, added_rels
