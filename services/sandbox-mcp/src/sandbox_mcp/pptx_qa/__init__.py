"""Automated geometric and visual QA engine for generated & mutated PowerPoint (.pptx) decks.

Runs offline in pure Python + `lxml` inside the isolated Office executor on every `create_pptx` and
`mutate_pptx` call (as well as `office_preview_slides`), catching:
- Text overflow past shape bounds (including inherited layout/master placeholder sizes & mixed-size runs)
- Text/shape and text/table collisions (including overflow collisions & master static footers)
- Out-of-bounds / edge-clipped shapes and tables (measured by true summed row heights)
- WCAG contrast failures (text-on-fill and invisible accent bars/nodes matching card surfaces)
- Micro-scaled typography relative to canvas scale
- Cramped or overflowing native table cells
"""
