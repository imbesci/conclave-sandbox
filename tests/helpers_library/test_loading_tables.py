from __future__ import annotations

import pytest
from sandbox_mcp.sandbox_helpers import csv_files


def test_open_document_conditions_in_named_ranges() -> None:
    """Opus 5.6 v13 M-1: ODS conditions (`table:content-validation`, `calcext:condition`, `style:map`) referencing
    post-table `<table:named-range>` definitions MUST export cleanly, while undeclared names and unsafe functions
    remain blocked!"""
    import io
    import zipfile

    from sandbox_mcp.office.audit import archives

    def _make_ods(
        *,
        validation_cond: str = "",
        cf_val: str = "",
        map_cond: str = "",
        named_ranges_xml: str = '<table:named-expressions><table:named-range table:name="TaxRate" table:base-cell-address="$Sheet1.$A$1" table:cell-range-address="$Sheet1.$B$1"/></table:named-expressions>',
    ) -> bytes:
        ns = (
            'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
            'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
            'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"'
        )
        styles_blk = (
            f'<office:automatic-styles><style:style style:name="ce1" style:family="table-cell">'
            f'<style:map style:condition="{map_cond}" style:apply-style-name="Default"/>'
            f"</style:style></office:automatic-styles>"
            if map_cond
            else ""
        )
        val_blk = (
            f'<table:content-validations><table:content-validation table:name="v1" table:condition="{validation_cond}"/></table:content-validations>'
            if validation_cond
            else ""
        )
        cf_blk = (
            f'<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:A10">'
            f'<calcext:condition calcext:value="{cf_val}" calcext:apply-style-name="Default"/>'
            f"</calcext:conditional-format></calcext:conditional-formats>"
            if cf_val
            else ""
        )
        content = (
            f'<?xml version="1.0" encoding="UTF-8"?>'
            f"<office:document-content {ns}>"
            f"{styles_blk}"
            f"<office:body><office:spreadsheet>"
            f"{val_blk}"
            f'<table:table table:name="Sheet1">'
            f"<table:table-row><table:table-cell/></table:table-row>"
            f"{cf_blk}"
            f"</table:table>"
            f"{named_ranges_xml}"
            f"</office:spreadsheet></office:body></office:document-content>"
        ).encode()
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("mimetype", b"application/vnd.oasis.opendocument.spreadsheet")
            zf.writestr("content.xml", content)
        return buf.getvalue()

    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond="of:is-true-formula([.A1]&gt;TaxRate)"), expect_ooxml=True
        )
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(_make_ods(cf_val="formula-is([.A1]&gt;TaxRate)"), expect_ooxml=True)
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(_make_ods(map_cond="formula-is([.A1]&gt;TaxRate)"), expect_ooxml=True)
        is None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond="of:is-true-formula([.A1]&gt;NoSuchName)"), expect_ooxml=True
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(cf_val="formula-is([.A1]&gt;NoSuchName)"), expect_ooxml=True
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(validation_cond='of:is-true-formula(WEBSERVICE("http://evil.example")&gt;TaxRate)'),
            expect_ooxml=True,
        )
        is not None
    )
    assert (
        archives.audit_ooxml_zip_stream(
            _make_ods(
                validation_cond="of:is-true-formula([.A1]&gt;BadExpr)",
                named_ranges_xml='<table:named-expressions><table:named-expression table:name="BadExpr" table:expression="of:=WEBSERVICE(&quot;http://evil.example&quot;)"/></table:named-expressions>',
            ),
            expect_ooxml=True,
        )
        is not None
    )


def test_load_table_splits_a_csv_saved_with_semicolons_at_its_semicolons(tmp_path, capsys):
    eu = tmp_path / "eu.csv"
    eu.write_bytes(
        b'\xef\xbb\xbfName;Amount;Rate;Units;Due\r\nAcme;1.250,50;4,5;1.250;31.12.2025\r\n"Beta; Co";300;5;2.000;01.02.2026\r\n'
    )
    df = csv_files.load_table(str(eu))
    assert list(df.columns) == ["Name", "Amount", "Rate", "Units", "Due"]
    assert df["Name"].tolist() == ["Acme", "Beta; Co"]
    assert df["Amount"].tolist() == ["1.250,50", "300"]
    assert df["Rate"].tolist() == [4.5, 5.0]
    assert df["Units"].tolist() == ["1.250", "2.000"]
    assert df["Due"].tolist() == ["31.12.2025", "01.02.2026"]
    csv_files.inspect_files(str(eu))
    assert "2x5" in capsys.readouterr().out
    assert csv_files.load_table(str(eu), sep=";", thousands=".", decimal=",")["Amount"].tolist() == [
        1250.5,
        300,
    ]

    dots = tmp_path / "dots.csv"
    dots.write_text("Name;Rate;Amount\nAcme;4.5;1,250\nBeta;5.25;2,000\n", encoding="utf-8")
    df = csv_files.load_table(str(dots))
    assert df["Rate"].tolist() == [4.5, 5.25] and df["Amount"].tolist() == ["1,250", "2,000"]


@pytest.mark.parametrize(
    ("text", "columns", "first"),
    [
        ("Name,Notes\nAcme,senior; secured\nBeta,none\n", ["Name", "Notes"], ["Acme", "senior; secured"]),
        ('Name,"Notes; other"\nAcme,"a; b"\nBeta,"c; d"\n', ["Name", "Notes; other"], ["Acme", "a; b"]),
        ("A;B,Rate\nUS;CA,1.5\n", ["A;B", "Rate"], ["US;CA", 1.5]),
        ("Notes\nsenior; secured\nnone\n", ["Notes"], ["senior; secured"]),
        ("a;b\tc\nd;e\tf\n", ["a;b\tc"], ["d;e\tf"]),
    ],
)
def test_load_table_reads_other_csvs_at_their_commas(tmp_path, text, columns, first):
    path = tmp_path / "plain.csv"
    path.write_text(text, encoding="utf-8")
    df = csv_files.load_table(str(path))
    assert list(df.columns) == columns and df.iloc[0].tolist() == first
