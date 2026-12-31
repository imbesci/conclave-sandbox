"""PDF memos: values as a reader expects them, and names in scripts Helvetica can't write."""

from __future__ import annotations

import io

import pypdf
import pytest
from sandbox_mcp.deliverables.pdf_memo import build_ic_memo_pdf
from sandbox_mcp.office.provenance import DeliverableProvenance


def _memo(
    *, text: str = "Fine.", rows: list | None = None, title: str = "Memo", sources: list[str] | None = None
) -> bytes:
    return build_ic_memo_pdf(
        title=title,
        sections=[{"heading": "Summary", "text": text}],
        tables=[{"name": "Figures", "columns": ["Line", "Value"], "rows": rows or []}],
        provenance=DeliverableProvenance(
            space_id="s", epoch=1, task_id="t", root_task_id="t", sources=sources or []
        ),
    )


def _text(pdf: bytes) -> str:
    return "\n".join(p.extract_text() for p in pypdf.PdfReader(io.BytesIO(pdf)).pages)


def test_table_values_are_rounded_alike_and_missing_ones_say_so() -> None:
    text = _text(
        _memo(
            rows=[["Net", 0.1 + 0.2], ["Gross", 1234.5], ["Fees", None], ["Tax", float("nan")], ["Note", ""]]
        )
    )
    assert "None" not in text and "nan" not in text and "0.30000000000000004" not in text
    assert "Net | 0.3" in text and "Gross | 1,234.5" in text
    assert [line for line in ("Fees", "Tax", "Note") if f"{line} | n/a" in text] == ["Fees", "Tax", "Note"]


def test_other_alphabets_are_written_and_can_be_copied() -> None:
    pdf = _memo(title="Żabka Łódź", text="Αθήνα, Москва and İstanbul 🚀")
    text = _text(pdf)
    assert all(name in text for name in ("Żabka Łódź", "Αθήνα", "Москва", "İstanbul"))
    assert pypdf.PdfReader(io.BytesIO(pdf)).metadata.title == "Żabka Łódź"
    assert pdf == _memo(title="Żabka Łódź", text="Αθήνα, Москва and İstanbul 🚀")


def test_a_script_without_letters_is_refused_but_not_for_a_source_name() -> None:
    with pytest.raises(ValueError, match="docx"):
        _memo(text="東京の会社")
    assert "Fine." in _text(_memo(sources=["東京.pdf"]))


def test_plain_text_needs_no_embedded_font() -> None:
    assert b"FontFile2" not in _memo(text="Café – 10 €")
