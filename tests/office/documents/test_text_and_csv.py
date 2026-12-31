from __future__ import annotations

import io
import zipfile

import pytest
from sandbox_mcp.office.any_format import export_office_content
from sandbox_mcp.office.docx.creating import create_docx
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.office.pptx.inspecting import inspect_pptx
from sandbox_mcp.office.xlsx.creating import create_xlsx
from sandbox_mcp.office.xlsx.inspecting import inspect_xlsx

from tests.office.documents.helpers import _prov


def test_escape_spreadsheet_text_handles_leading_whitespace_control_chars_and_negative_numbers():
    from sandbox_mcp.office.xml_basics import escape_spreadsheet_text

    assert escape_spreadsheet_text("=1+1") == "'=1+1"
    assert escape_spreadsheet_text(" =1+1") == "' =1+1"
    assert escape_spreadsheet_text("  +SUM(A1:A2)") == "'  +SUM(A1:A2)"
    assert escape_spreadsheet_text(" -1+1") == "' -1+1"
    assert escape_spreadsheet_text("  @SUM(1,2)") == "'  @SUM(1,2)"
    assert escape_spreadsheet_text("-1+1") == "'-1+1"
    assert escape_spreadsheet_text("\tplain") == "'\tplain"
    assert escape_spreadsheet_text("\t-42") == "'\t-42"
    assert escape_spreadsheet_text("\nplain") == "'\nplain"
    assert escape_spreadsheet_text("\rplain") == "'\rplain"
    assert escape_spreadsheet_text("\x00 =1+1") == "' =1+1"

    assert escape_spreadsheet_text("-42") == "-42"
    assert escape_spreadsheet_text("-3.14") == "-3.14"
    assert escape_spreadsheet_text("-0.5") == "-0.5"
    assert escape_spreadsheet_text("42") == "42"
    assert escape_spreadsheet_text("hello") == "hello"
    assert escape_spreadsheet_text("") == ""

    wb_bytes, _ = create_xlsx(
        title="Formula Guard",
        tables=[
            {
                "name": "Check",
                "columns": ["Label", "Value", "Note"],
                "rows": [["Loss", -42, " =1+1"], ["Delta", "-3.14", "\t=CMD()"]],
            }
        ],
        provenance=_prov(),
    )
    csv_out = export_office_content(wb_bytes, filename="guard.xlsx", table_format="csv")["content"]
    assert "'-42" not in csv_out and "-42" in csv_out
    assert "'-3.14" not in csv_out and "-3.14" in csv_out
    assert "' =1+1" in csv_out
    assert "'\t=CMD()" in csv_out


def _absolute_targets(deck: bytes) -> bytes:
    """The same deck with package-absolute relationship targets, which python-pptx and hand-written decks use."""
    import posixpath
    import re

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(deck)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name.startswith("ppt/") and name.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(name))
                data = re.sub(
                    r'Target="(?!/)([^":]+)"',
                    lambda m, base=base: f'Target="/{posixpath.normpath(posixpath.join(base, m.group(1)))}"',
                    data.decode(),
                ).encode()
            dst.writestr(name, data)
    return out.getvalue()


def test_a_deck_with_absolute_relationship_targets_can_be_mutated():
    from sandbox_mcp.office.audit.output_checks import verify_office_output_invariants

    made, _ = create_pptx(
        title="Deck",
        provenance=_prov(),
        sections=[
            {"heading": "One", "text": "Alpha", "notes": "First"},
            {"heading": "Two", "text": "Beta", "notes": "Second"},
        ],
    )
    deck = _absolute_targets(made)
    with zipfile.ZipFile(io.BytesIO(deck)) as z:
        assert 'Target="/ppt/slides/slide1.xml"' in z.read("ppt/_rels/presentation.xml.rels").decode()

    same, _ = mutate_pptx(
        deck, [{"op": "replace_text", "find": "nowhere", "replace": "nowhere"}], provenance=_prov()
    )
    verify_office_output_invariants(same, original_bytes=deck, fmt="pptx", expected_provenance=_prov())
    before = len(inspect_pptx(deck)["slides"])
    assert len(inspect_pptx(same)["slides"]) == before

    noted, _ = mutate_pptx(
        deck,
        [{"op": "set_speaker_notes", "slide_index": before - 1, "notes": "Rewritten"}],
        provenance=_prov(),
    )
    with zipfile.ZipFile(io.BytesIO(noted)) as z:
        notes = [z.read(n).decode() for n in z.namelist() if n.startswith("ppt/notesSlides/notesSlide")]
    assert sum("Rewritten" in n for n in notes) == 1 and not any("Second" in n for n in notes)

    fewer, _ = mutate_pptx(deck, [{"op": "delete_slide", "slide_index": before - 1}], provenance=_prov())
    with zipfile.ZipFile(io.BytesIO(fewer)) as z:
        left = [z.read(n).decode() for n in z.namelist() if n.startswith("ppt/notesSlides/notesSlide")]
    assert len(inspect_pptx(fewer)["slides"]) == before - 1
    assert not any("Second" in n for n in left) and any("First" in n for n in left)


def test_office_errors_say_what_went_wrong():
    import asyncio

    from sandbox_mcp.office_worker.errors import _safe_error_message
    from sandbox_mcp.office_worker.in_process import run_office_worker
    from sandbox_mcp.office_worker.limits import OfficeWorkerError

    deck, _ = create_pptx(title="Deck", provenance=_prov(), sections=[{"heading": "One", "text": "Alpha"}])
    book, _ = create_xlsx(
        title="Book", provenance=_prov(), tables=[{"name": "T", "columns": ["K"], "rows": [["a"]]}]
    )
    memo, _ = create_docx(title="Memo", provenance=_prov(), sections=[{"heading": "One", "text": "Alpha"}])

    def refusal(data: bytes, *operations) -> str:
        params = {"filename": None, "operations": list(operations)}
        with pytest.raises(OfficeWorkerError) as failed:
            asyncio.run(run_office_worker("mutate", data=data, params=params, provenance=_prov()))
        return str(failed.value)

    fine = {"op": "replace_text", "find": "a", "replace": "b"}
    assert refusal(deck, fine, {"op": "replace_text", "old": "a", "new": "b"}) == (
        "operation 1 (replace_text) is missing `find`; fields given: new, old"
    )
    assert (
        refusal(book, {"op": "set_cell", "value": 1})
        == "operation 0 (set_cell) is missing `cell`; fields given: value"
    )
    assert "operation 0 (replace_text) is missing `find`" in refusal(
        memo, {"op": "replace_text", "replace": "b"}
    )
    assert refusal(deck, "replace_text") == "operation 0 must be an object with an `op`, not str"
    assert "unsupported PowerPoint mutation op: noop" in refusal(deck, {"op": "noop"})

    broken = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(deck)) as src, zipfile.ZipFile(broken, "w") as dst:
        for name in src.namelist():
            if name != "ppt/slides/slide1.xml":
                dst.writestr(name, src.read(name))
    assert "slide1.xml" in refusal(broken.getvalue(), fine)

    assert _safe_error_message(KeyError("x")) == "KeyError: 'x'"
    assert _safe_error_message(RuntimeError("one\n  two")) == "RuntimeError: one two"
    assert _safe_error_message(RuntimeError()) == "RuntimeError"
    assert len(_safe_error_message(ValueError("x" * 5000))) == 300


def test_csv_saved_with_semicolons_is_shown_with_its_figures_whole():
    data = b'Name;Amount;Units\r\nAcme;1.250,50;1.250\r\n\r\n"Beta; Co";300;=1+1\r\n'
    rows = inspect_xlsx(data, filename="eu.csv")["sheets"][0]["rows"]
    assert {c["cell"]: c["value"] for r in rows for c in r["cells"]} == {
        "A1": "Name",
        "B1": "Amount",
        "C1": "Units",
        "A2": "Acme",
        "B2": "1.250,50",
        "C2": "1.250",
        "A4": "Beta; Co",
        "B4": "300",
        "C4": "=1+1",
    }
    shown = export_office_content(data, filename="eu.csv", table_format="markdown")["content"]
    assert "| Acme | 1.250,50 | 1.250 |" in shown

    plain = export_office_content(
        b"Name,Notes\nAcme,a; b\nBeta,none\n", filename="p.csv", table_format="markdown"
    )["content"]
    assert "| Acme | a; b |" in plain


def test_csv_cells_are_shown_as_the_file_has_them():
    written = [
        "1",
        "0",
        "2",
        "-3",
        "0.1",
        "1234.5",
        "00123",
        "12345678901234567890",
        "123456789012345",
        "1E5",
        "1.50",
        "+441234",
        "true",
        "yes",
        "no",
        "NaN",
        "2025-12-31",
        "31.12.2025",
        "1,250",
        "5%",
        "=1+1",
    ]
    data = ("Name,Code\n" + "".join(f'r,"{v}"\n' for v in written)).encode()
    cells = {
        c["cell"]: c for r in inspect_xlsx(data, filename="ids.csv")["sheets"][0]["rows"] for c in r["cells"]
    }
    assert [cells[f"B{i}"]["formatted"] for i in range(2, len(written) + 2)] == written
    values = [cells[f"B{i}"]["value"] for i in range(2, len(written) + 2)]
    assert values == [1.0, 0.0, 2.0, -3.0, 0.1, 1234.5, *written[6:]]
    assert not any(isinstance(v, bool) for v in values)
    shown = export_office_content(data, filename="ids.csv", table_format="markdown")["content"]
    assert all(f"| r | {v} |" in shown for v in written)

    rows = inspect_xlsx(b"a,b\n\n1,2,3\nx\n", filename="gaps.csv")["sheets"][0]["rows"]
    assert [(c["cell"], c["value"]) for r in rows for c in r["cells"]] == [
        ("A1", "a"),
        ("B1", "b"),
        ("A3", 1.0),
        ("B3", 2.0),
        ("C3", 3.0),
        ("A4", "x"),
    ]
