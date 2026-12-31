"""Draws on one slide: it knows the theme and the size of the slide, numbers the shapes and collects their XML."""

from __future__ import annotations

from typing import Any, NamedTuple

from sandbox_mcp.pptx_builder.assets import SlideAssets
from sandbox_mcp.pptx_builder.shapes import _para, _rect_shape, _ShapeSeq, _slide_shell, _text_shape
from sandbox_mcp.pptx_builder.text_fit import _estimate_fit_font_sz, _estimate_text_block_h_emu
from sandbox_mcp.pptx_builder.theme_colors import _canvas_scale, _fs, _sc
from sandbox_mcp.pptx_builder.themes import DeckTheme


class Box(NamedTuple):
    x: int
    y: int
    w: int
    h: int

    @property
    def bottom(self) -> int:
        return self.y + self.h


class SlidePen:
    """Sizes are written for a 13.33 x 7.5 inch slide: `emu` and `pt` scale them to this one."""

    def __init__(self, theme: DeckTheme, assets: SlideAssets | None = None) -> None:
        self.theme = theme
        self.assets = assets or SlideAssets()
        self.scale = _canvas_scale(theme)
        self.seq = _ShapeSeq()
        self.shapes: list[str] = []
        self.rels: list[tuple[str, str]] = []

    @property
    def margin(self) -> int:
        return max(self.emu(457_200), int(self.theme.slide_w * 0.052))

    def emu(self, size: int) -> int:
        return _sc(size, self.scale)

    def pt(self, hundredths: int) -> int:
        return _fs(hundredths, self.scale)

    def slide(self, background: str | None) -> tuple[str, list[tuple[str, str]]]:
        return _slide_shell(self.shapes, bg_hex=background), self.rels

    def add_media(self, name: str, data: bytes) -> str:
        """Add a file to the deck, numbered, and return the relationship that points to it."""
        self.assets.media_counter[0] += 1
        stem, ext = name.rsplit(".", 1)
        file_name = f"{stem}{self.assets.media_counter[0]}.{ext}"
        self.assets.media_out.append((f"ppt/media/{file_name}", data))
        used = {rel_id for rel_id, _ in self.rels}
        number = 10 + len(self.rels)
        while f"rId{number}" in used:
            number += 1
        self.rels.append((f"rId{number}", f"../media/{file_name}"))
        return f"rId{number}"

    def rect(self, name: str, box: Box, fill: str, scheme: str | None = None) -> None:
        self.shapes.append(_rect_shape(self.seq, name, *box, fill=fill, fill_scheme=scheme, theme=self.theme))

    def card(self, name: str, box: Box, *, radius: int, fill: str | None = None) -> None:
        self.shapes.append(
            _rect_shape(
                self.seq,
                name,
                *box,
                fill=fill or self.theme.surface,
                border=self.theme.border,
                border_w=self.emu(9525),
                rounded=True,
                radius_adj=radius,
            )
        )

    def text(
        self,
        name: str,
        box: Box,
        paragraphs: list[str],
        *,
        insets: tuple[int, int, int, int] = (0, 0, 0, 0),
        anchor: str = "t",
    ) -> None:
        """The insets are left, top, right and bottom."""
        left, top, right, bottom = insets
        self.shapes.append(
            _text_shape(
                self.seq,
                name,
                *box,
                paragraphs,
                l_ins=left,
                t_ins=top,
                r_ins=right,
                b_ins=bottom,
                anchor=anchor,
            )
        )

    def heading(self, text: str, size: int, color: str | None = None, **style: Any) -> str:
        return _para(
            text,
            sz=size,
            color=color or self.theme.title,
            bold=True,
            parse_bold=False,
            font=self.theme.heading_font,
            theme=self.theme,
            **style,
        )

    def note(self, text: str, size: int, color: str | None = None, **style: Any) -> str:
        return _para(
            text,
            sz=size,
            color=color or self.theme.muted,
            parse_bold=False,
            font=self.theme.body_font,
            theme=self.theme,
            **style,
        )

    def body(self, text: str, size: int, *, after: int = 0, spacing: int = 118_000) -> str:
        return _para(
            text,
            sz=size,
            color=self.theme.text,
            bold_color=self.theme.title,
            spc_aft=after,
            ln_spc_pct=spacing,
            font=self.theme.body_font,
        )

    def bullets(
        self,
        texts: list[str],
        size: int,
        *,
        after: int,
        spacing: int = 118_000,
        color: str | None = None,
        scheme: str | None = "accent1",
    ) -> list[str]:
        """The bullet signs have the accent color, unless another `color` comes with its own `scheme`."""
        return [
            _para(
                text,
                sz=size,
                color=self.theme.text,
                bold_color=self.theme.title,
                spc_aft=self.pt(after),
                ln_spc_pct=spacing,
                bullet_color=color or self.theme.accent,
                bullet_scheme=scheme,
                font=self.theme.body_font,
                theme=self.theme,
            )
            for text in texts
        ]

    def fit(
        self,
        texts: list[str],
        w: int,
        h: int,
        *,
        base: int,
        least: int,
        line: float = 1.25,
        gap: float = 0.0,
        bold: bool = False,
    ) -> int:
        """The biggest font size, from `base` down to `least`, at which the texts stay inside the box."""
        return _estimate_fit_font_sz(
            texts,
            w,
            h,
            base_sz=self.pt(base),
            min_sz=self.pt(least),
            line_mult=line,
            extra_para_pt=gap * self.scale,
            bold=bold,
        )

    def height(
        self, texts: list[str], w: int, size: int, *, after: int | None = None, bold: bool = False
    ) -> int:
        return _estimate_text_block_h_emu(
            texts,
            w,
            sz_hundredths=size,
            spc_aft_hundredths=self.pt(after) if after is not None else 600,
            bold=bold,
        )
