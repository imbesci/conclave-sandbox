from __future__ import annotations

from typing import Any

from sandbox_mcp.pptx_templates.xml_names import _HEX3_RE, _HEX6_RE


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
        h_deg, s, l = _hex_to_hsl(hx)
        if contrast_ratio(hx, bg_hex) >= min_bg and contrast_ratio(hx, surface_hex) >= min_surf:
            return hx
        steps = (
            [l + d for d in (0.12, 0.22, 0.32, 0.42)]
            if dark_bg
            else [l - d for d in (0.10, 0.20, 0.30, 0.40)]
        )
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

    ah, asat, al = _hex_to_hsl(normalize_hex(accent_hex) or "2563EB")
    ph, psat, _pl = _hex_to_hsl(normalize_hex(primary_hex) or "0F172A")
    base_s = max(0.28, min(0.76, asat if asat >= 0.18 else max(0.32, psat)))
    base_l = max(0.54, min(0.72, al)) if dark_bg else max(0.24, min(0.35, al))

    harmonic_specs = (
        (ah + 24.0, base_s * 0.90, base_l + (0.08 if dark_bg else 0.02)),
        (ah - 26.0, base_s * 0.90, base_l - (0.06 if dark_bg else 0.04)),
        (ah + 145.0, min(0.55, base_s * 0.78), base_l),
        (ah + 52.0, base_s * 0.78, base_l + (0.04 if dark_bg else -0.03)),
        (ah + 195.0, min(0.52, base_s * 0.72), base_l),
        (ph, max(0.18, psat * 0.85), 0.66 if dark_bg else 0.30),
    )
    for hh, ss, ll in harmonic_specs:
        if len(out) >= count:
            break
        cand = _harden_dual(_hsl_to_hex(hh, ss, ll))
        if _valid(cand, out):
            out.append(cand)

    for fb_l in (0.70, 0.58, 0.80, 0.48) if dark_bg else (0.28, 0.42, 0.18, 0.50):
        if len(out) >= count:
            break
        cand = _harden_dual(_hsl_to_hex(ah, max(0.15, base_s * 0.5), fb_l))
        if (
            cand not in out
            and contrast_ratio(cand, bg_hex) >= 1.8
            and contrast_ratio(cand, surface_hex) >= 1.8
        ):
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
    target = (
        prefer_light if contrast_ratio(prefer_light, bg) >= contrast_ratio(prefer_dark, bg) else prefer_dark
    )
    for step in range(1, 11):
        cand = blend_hex(fg, target, step / 10.0)
        if contrast_ratio(cand, bg) >= min_ratio:
            return cand
    return target
