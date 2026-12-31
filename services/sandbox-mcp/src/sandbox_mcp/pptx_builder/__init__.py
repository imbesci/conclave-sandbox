"""Corporate & executive PowerPoint (.pptx) builder for Conclave sandbox deliverables.

Supports:
- Corporate PowerPoint template inheritance (Slide Masters, named Slide Layouts, native `<p:ph>`
  placeholders, extracted `<a:clrScheme>` / `<a:fontScheme>`, slide dimensions, and `<a:schemeClr>`
  theme color references) as well as shape-styled decks (e.g., Canva exports)
- Full custom Brand Kits (arbitrary brand colors with automatic WCAG contrast guarantees, custom
  heading/body typography, corporate logos for light & dark surfaces, custom footers) plus curated
  built-in presets (`institutional`, `midnight`, `forest`, `executive_slate`, `burgundy`, `warm_sand`, `cobalt_dark`)
- Offline native DrawingML vector icon library (`pptx_icons`) integrated into KPI cards, column cards,
  callout banners, `icon_grid` capability slides, and `process` / `timeline` slides
- Aspect-ratio-locked slide images, auto-proportioned native financial tables, anti-overflow font
  scaling, and 220-DPI deterministic matplotlib charts synchronized with the active corporate palette
"""
