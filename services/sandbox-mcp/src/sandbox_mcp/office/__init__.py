"""Extend-HQ Office Processors for Conclave Sandbox (Word, Excel, PowerPoint).

Embeds Extend-HQ's Rust-backed processors for all Office file parsing, inspection, calculation,
creation, editing, updating, and mutation:
- Word (`.docx`, `.doc`, `.odt`): `extend_pages` (Rust native parser, structured blocks/revisions/comments,
  HTML/MD/CSV export) paired with `lxml`-based namespace-preserving OOXML creation & run-level mutation +
  mandatory `extend_pages` round-trip verification.
- Excel (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.csv`): `duke_sheets` (Rust native workbook creator, reader,
  editor, multithreaded Excel formula calculation engine, and serializer) with lexical allow-list formula
  validation and Purview/MIP metadata preservation.
- PowerPoint (`.pptx`, `.ppt`, `.odp`, `.odg`): `extend_slides` (Rust native parser, format detection,
  slide/shape/table/notes/citation extraction) paired with `lxml`-based namespace-preserving DrawingML
  creation & run-level mutation + mandatory `extend_slides` round-trip verification.

Security & compliance guarantees:
- Aligned archive bounds (`MAX_ARCHIVE_ENTRIES`, `MAX_ARCHIVE_ENTRY_BYTES`, `MAX_ARCHIVE_TOTAL_BYTES`,
  `MAX_OFFICE_INPUT_BYTES`, `MAX_ARCHIVE_RATIO`) enforced BEFORE Rust parsing (H1, M8).
- Lexical Excel formula parser & strict pure-function allow-list enforced on EVERY cell formula AND
  EVERY defined name (`refers_to`), blocking `WEBSERVICE`, `HYPERLINK`, `IMAGE`, `INDIRECT`, `ENCODEURL`,
  `EVALUATE`, `CMD`, `DDE`, `CALL`, `REGISTER`, `_xlfn.*`, `_xll.*`, and external workbook links `[...]`
  while supporting valid string literals, quoted sheet names, and normal sheet names (C1, H3).
- `lxml.etree` with `resolve_entities=False, no_network=True, huge_tree=False` preserves every OOXML
  namespace prefix (`mc:Ignorable`, `w14`/`w15`/`wp14`/`p14`, etc.) with zero global state mutation (C2).
- `extend_pages`-matched content block resolution + pre-resolved element targets prevent bookmark/SDT
  offset bugs and multi-operation index drift (C3).
- Run-level text splicing preserves hyperlinks, inline drawings/images, fields, comment anchors, mixed
  formatting, and existing tracked changes (H6).
- Merges `Conclave*` properties into existing `docProps/custom.xml` and preserves Purview/MIP
  `MSIP_Label_*` properties and `docMetadata/*` (`LabelInfo.xml`) across mutations (H5).
- Strips VBA macros, ActiveX controls, unsafe OLE embeddings, and dangerous external relationships
  (`attachedTemplate`, `oleObject`, `externalLinkPath`) before stamping Conclave verification (M6).
- Deterministic ZIP entry order and timestamps (`_FIXED_ZIP_TIME`) for SHA-256 approval stability (H4).
"""
