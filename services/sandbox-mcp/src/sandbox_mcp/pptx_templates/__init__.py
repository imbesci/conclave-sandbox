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
