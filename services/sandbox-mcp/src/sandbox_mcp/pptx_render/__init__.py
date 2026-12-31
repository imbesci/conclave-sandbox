"""Offline approximate PowerPoint (.pptx) slide renderer using Pillow + lxml.

Renders slides to PNG/JPEG preview images directly inside the isolated, network-free sandbox
without requiring LibreOffice or Keynote. Supports:
- Slide Master -> Slide Layout -> Slide inheritance (backgrounds, static shapes, pictures, placeholders)
- Full DrawingML colors (`srgbClr`, `schemeClr` + `clrMap`/`clrMapOvr`, `sysClr`, `tint`/`shade`/`lumMod`/`lumOff`)
- Shapes (`rect`, `roundRect`, `ellipse`, `line`, `triangle`, arrows, and `custGeom` vector paths for icons)
- Recursive `<p:grpSp>` coordinate transforms (rendering grouped corporate icons cleanly)
- Embedded raster pictures (`<p:pic>`) with `<a:srcRect>` crop, canvas-clamped resizing, and pixel-bomb bounds
- Native `<a:tbl>` tables with gridCol widths, row heights, fills, borders, and aligned wrapped text
- Rich `<p:sp>` text frames with inherited placeholder styles, bold runs, bullet chars, alignment, and wrapping
"""
