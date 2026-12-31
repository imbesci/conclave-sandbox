from __future__ import annotations

from pathlib import Path
from typing import Any


def _find_font_paths() -> tuple[str | None, str | None, str | None, str | None]:
    """Locate crisp TTF fonts accessible inside macOS seatbelt, Linux containers, and venvs."""
    dirs: list[Path] = []
    try:
        import matplotlib

        dirs.append(Path(matplotlib.get_data_path()) / "fonts" / "ttf")
    except Exception:
        pass
    try:
        dirs.append(Path(__file__).resolve().parents[1] / "fonts")
    except Exception:
        pass
    dirs.extend(
        [
            Path("/usr/share/fonts/truetype/dejavu"),
            Path("/usr/share/fonts/dejavu"),
            Path("/System/Library/Fonts/Supplemental"),
            Path("/System/Library/Fonts"),
        ]
    )

    def _pick(names: tuple[str, ...]) -> str | None:
        for d in dirs:
            if not d.is_dir():
                continue
            for n in names:
                p = d / n
                if p.is_file():
                    return str(p)
        return None

    sans_reg = _pick(("DejaVuSans.ttf", "Arial.ttf", "Helvetica.ttc", "LiberationSans-Regular.ttf"))
    sans_bold = _pick(("DejaVuSans-Bold.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf")) or sans_reg
    serif_reg = _pick(("DejaVuSerif.ttf", "Georgia.ttf", "Times New Roman.ttf")) or sans_reg
    serif_bold = _pick(("DejaVuSerif-Bold.ttf", "Georgia Bold.ttf")) or sans_bold
    return sans_reg, sans_bold, serif_reg, serif_bold


_FONT_PATHS: tuple[str | None, str | None, str | None, str | None] | None = None


def _get_font(
    ImageFont: Any, *, size_px: int, bold: bool = False, serif: bool = False, cache: dict[Any, Any]
) -> Any:
    global _FONT_PATHS
    if _FONT_PATHS is None:
        _FONT_PATHS = _find_font_paths()
    sz = max(7, min(320, size_px))
    key = (sz, bold, serif)
    if key in cache:
        return cache[key]
    s_reg, s_bold, f_reg, f_bold = _FONT_PATHS
    path = (f_bold if bold else f_reg) if serif else (s_bold if bold else s_reg)
    font = None
    if path:
        try:
            font = ImageFont.truetype(path, sz)
        except Exception:
            font = None
    if font is None:
        try:
            font = ImageFont.load_default(size=sz)
        except TypeError:
            font = ImageFont.load_default()
    cache[key] = font
    return font
