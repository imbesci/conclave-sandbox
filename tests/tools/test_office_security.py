from __future__ import annotations

from conclave_mcp_kit import ArtifactStore

from tests.tools.helpers import CSV, artifact, compliance_person, epoch_of, labels, payload, text, tool


async def test_office_files_pass_security_controls(core, stack, world, task):
    """End-to-end security regression tests covering audit findings H1, H2, H4, M1, M5, M9, and #13."""
    import io
    import zipfile

    s = stack["session"].url
    compliance_person(core, s)
    t = task()
    credit_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode()
    )
    await tool(core, stack, t, "load_data", {"artifact_id": credit_art})

    falcon_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["falcon"]], "secret.docx", b"PK\x03\x04"
    )
    for tname, extra in (
        ("office_inspect", {}),
        ("office_mutate", {"operations": [{"op": "append_paragraph", "text": "x"}]}),
    ):
        r_forb = await tool(core, stack, t, tname, {"artifact_id": falcon_art, **extra})
        r_miss = await tool(core, stack, t, tname, {"artifact_id": "art_nonexistent_999", **extra})
        assert r_forb.is_error and r_miss.is_error and text(r_forb) == text(r_miss)

    big_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "huge.xlsx", b"A" * 10_500_000
    )
    r_big_art = await tool(core, stack, t, "office_inspect", {"artifact_id": big_art})
    assert r_big_art.is_error and "exceeds maximum input size" in text(r_big_art).lower()

    zbomb_buf = io.BytesIO()
    with zipfile.ZipFile(zbomb_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", b"A" * 12_000_000)
    zb_art = await artifact(
        core,
        stack,
        "room",
        epoch_of(core, stack, "room"),
        [world["credit"]],
        "bomb.docx",
        zbomb_buf.getvalue(),
    )
    r_zb_art = await tool(core, stack, t, "office_inspect", {"artifact_id": zb_art})
    assert r_zb_art.is_error and "size limit" in text(r_zb_art).lower()
    await tool(core, stack, t, "load_data", {"artifact_id": zb_art, "path": "bomb.docx"})
    r_zb_path = await tool(core, stack, t, "office_inspect", {"path": "bomb.docx"})
    assert r_zb_path.is_error and "size limit" in text(r_zb_path).lower()

    t_m1 = task()
    created_xl = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "xlsx",
            "path": "m1/book.xlsx",
            "title": "Secret Model",
            "tables": [{"name": "T", "columns": ["A"], "rows": [[1.0]]}],
        },
    )
    xl_art_id = payload(created_xl)["artifact_id"]
    err_insp = await tool(
        core, stack, t_m1, "office_inspect", {"artifact_id": xl_art_id, "sheet_name": "DoesNotExist"}
    )
    assert err_insp.is_error
    assert world["credit"] in labels(err_insp), (
        "M1: error result after reading labeled artifact must carry labels"
    )
    m1_ledger = core.get(f"{s}/v1/tasks/{t_m1}/label-set").json()["label_ids"]
    assert world["credit"] in m1_ledger

    await tool(
        core,
        stack,
        t,
        "python",
        {
            "code": (
                "import bz2, gzip, io, lzma, zipfile\n"
                "# Nested workbook inside word/embeddings/secret.xlsx\n"
                "inner = io.BytesIO()\n"
                "with zipfile.ZipFile(inner, 'w') as z:\n"
                "    z.writestr('xl/sharedStrings.xml', '<sst><si><t>AKIAIOSFODNN7EXAMPLE</t></si></sst>')\n"
                "with zipfile.ZipFile('nested.bin', 'w') as z:\n"
                "    z.writestr('word/embeddings/secret.xlsx', inner.getvalue())\n"
                "# .xlsb with UTF-16LE sharedStrings.bin (odd offset!)\n"
                "with zipfile.ZipFile('book.xlsb', 'w') as z:\n"
                "    z.writestr('xl/sharedStrings.bin', b'\\x01' + 'AKIAIOSFODNN7EXAMPLE'.encode('utf-16-le'))\n"
                "# .docm with XML numeric entity encoding &#65;KIA...\n"
                "with zipfile.ZipFile('macro.docm', 'w') as z:\n"
                "    z.writestr('word/document.xml', '<w:t>&#65;KIAIOSFODNN7EXAMPLE</w:t>')\n"
                "# Split XML runs with >500-char tag between parts (N3!)\n"
                "long_tag = '<w:rPr ' + ('a=\"1\" ' * 100) + '/>'\n"
                "split_buf = io.BytesIO()\n"
                "with zipfile.ZipFile(split_buf, 'w') as z:\n"
                "    z.writestr('word/document.xml', '<w:p><w:r><w:t>AKIA</w:t></w:r>' + long_tag + '<w:r><w:t>IOSFODNN7EXAMPLE</w:t></w:r></w:p>')\n"
                "open('split.docx', 'wb').write(split_buf.getvalue())\n"
                "# 1-byte prefixed ZIP (N3!)\n"
                "open('prefixed.dat', 'wb').write(b'\\x00' + split_buf.getvalue())\n"
                "# Secret in text BEFORE clean tiny ZIP (Issue 1!)\n"
                "clean_zip = io.BytesIO()\n"
                "with zipfile.ZipFile(clean_zip, 'w') as z:\n"
                "    z.writestr('hello.txt', 'clean')\n"
                "open('prefix_secret.zip', 'wb').write(b'leak AKIAIOSFODNN7EXAMPLE ' + clean_zip.getvalue())\n"
                "# Secret in ZIP archive comment (Issue 1!)\n"
                "with zipfile.ZipFile('comment_secret.zip', 'w') as z:\n"
                "    z.writestr('hello.txt', 'clean')\n"
                "    z.comment = b'comment AKIAIOSFODNN7EXAMPLE'\n"
                "# Secret split across 262KB chunk boundary by >4KB XML tag (Issue 1!)\n"
                "pad = 'a' * (262144 - 10)\n"
                "huge_tag = '<w:rPr ' + ('b=\"1\" ' * 900) + '/>'\n"
                "open('chunk_split.xml', 'w').write('<doc>' + pad + 'AK' + huge_tag + 'I<t/>AIOSFODNN7EXAMPLE</doc>')\n"
                "# Nested prefixed ZIP inside outer ZIP (N3!)\n"
                "with zipfile.ZipFile('nested_prefixed.zip', 'w') as z:\n"
                "    z.writestr('inner.dat', b'\\x00' + inner.getvalue())\n"
                "# Gzipped, bz2, and xz compressed payloads (N3/Issue 1!)\n"
                "open('secret.gz', 'wb').write(gzip.compress(split_buf.getvalue()))\n"
                "open('secret.bz2', 'wb').write(bz2.compress(b'key AKIAIOSFODNN7EXAMPLE'))\n"
                "open('secret.xz', 'wb').write(lzma.compress(b'key AKIAIOSFODNN7EXAMPLE'))\n"
            )
        },
    )
    for bad_path in (
        "nested.bin",
        "book.xlsb",
        "macro.docm",
        "split.docx",
        "prefixed.dat",
        "prefix_secret.zip",
        "comment_secret.zip",
        "chunk_split.xml",
        "nested_prefixed.zip",
        "secret.gz",
        "secret.bz2",
        "secret.xz",
    ):
        exp_bad = await tool(core, stack, t, "export", {"path": bad_path})
        assert exp_bad.is_error and "credential" in text(exp_bad).lower(), (
            f"H4/N3/Issue 1 failed to block {bad_path}: {text(exp_bad)}"
        )

    pol_exp = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "All sandbox exports require approval",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.export",
            "stages": [{"role": "requester"}],
            "enabled": True,
        },
    ).json()
    pol_load = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Load data gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.load_data",
            "stages": [{"role": "requester"}],
            "enabled": True,
        },
    ).json()
    try:
        gated_insp = await tool(core, stack, t, "office_inspect", {"artifact_id": xl_art_id})
        assert not gated_insp.is_error and gated_insp.meta["conclave"]["status"] == "approval_required"
        gated_prev = await tool(core, stack, t, "office_preview_slides", {"artifact_id": xl_art_id})
        assert not gated_prev.is_error and gated_prev.meta["conclave"]["status"] == "approval_required"
        core.patch(
            f"{s}/v1/approval-policies/{pol_load['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()

        local_only = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "docx",
                "path": "h2/local.docx",
                "title": "Local Memo",
                "sections": [{"heading": "H", "text": "Draft"}],
                "export_artifact": False,
            },
        )
        assert not local_only.is_error and "artifact_id" not in payload(local_only)

        gated_create = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "docx",
                "path": "h2/local.docx",
                "title": "Local Memo",
                "sections": [{"heading": "H", "text": "Draft"}],
                "export_artifact": True,
            },
        )
        assert not gated_create.is_error and gated_create.meta["conclave"]["status"] == "approval_required"

        mut_args = {
            "path": "h2/local.docx",
            "output_path": "h2/mutated.docx",
            "operations": [{"op": "replace_text", "find": "Draft", "replace": "Final"}],
            "export_artifact": True,
        }
        gated_mut = await tool(core, stack, t, "office_mutate", mut_args)
        assert not gated_mut.is_error and gated_mut.meta["conclave"]["status"] == "approval_required"
        apr_id = gated_mut.meta["conclave"]["approval_id"]
        pending = core.get(f"{s}/v1/approvals", params={"principal_id": "ana"}).json()
        card = next(a for a in pending if a["approval_id"] == apr_id)
        assert card["summary"]["source"] == "h2/local.docx"
        assert card["summary"]["output_path"] == "h2/mutated.docx"
        assert card["summary"]["export_artifact"] is True
        approved_sha = card["summary"]["content_sha256"]

        sibling = task(parent=t)
        core.post(
            f"{s}/v1/tasks/{sibling}/reads",
            json={
                "server": "docs",
                "items": [{"label_id": world["credit"], "object_ref": "doc-sibling-new#0"}],
            },
        ).raise_for_status()

        assert (
            core.post(
                f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}
            ).json()["status"]
            == "approved"
        )
        retry_mut = await tool(core, stack, t, "office_mutate", mut_args)
        assert not retry_mut.is_error and payload(retry_mut)["artifact_id"].startswith("art_"), (
            "M5: retry failed after sibling read"
        )
        import hashlib

        mut_rec = core.get(f"{s}/v1/artifacts/{payload(retry_mut)['artifact_id']}").json()
        exported_bytes = await ArtifactStore().get(mut_rec["uri"])
        assert "sha256:" + hashlib.sha256(exported_bytes).hexdigest() == approved_sha, (
            "N6: exported bytes must EXACTLY match approved SHA-256"
        )
        assert "docs:doc-sibling-new#0" in payload(retry_mut)["sources"]
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol_exp['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()
        core.patch(
            f"{s}/v1/approval-policies/{pol_load['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()

    insp_ok = await tool(core, stack, t, "office_inspect", {"path": "h2/mutated.docx"})
    assert not insp_ok.is_error
    after_insp = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "docx",
            "path": "m9/summary.docx",
            "title": "Summary",
            "sections": [{"heading": "H", "text": "Done"}],
        },
    )
    assert not after_insp.is_error and "sandbox:office:inspect:mutated.docx" in payload(after_insp)["sources"]


def test_formula_linear_time_and_pdf_table_wrapping_symbols():
    """Pass2-M25 & M26: formula validation has no exponential ReDoS, and PDF memos wrap wide tables
    without losing trailing columns and transliterate ≥ / Δ / − / → cleanly instead of '?'."""
    import time

    from sandbox_mcp.deliverables.pdf_memo import build_ic_memo_pdf
    from sandbox_mcp.office.formulas.safety import is_safe_excel_formula as _is_safe_excel_formula
    from sandbox_mcp.office.provenance import DeliverableProvenance

    t0 = time.perf_counter()
    assert _is_safe_excel_formula("=" + "9" * 40 + "!") is False
    assert _is_safe_excel_formula("=SUM(A1:A10)+AVERAGE(B1:B10)-12.5") is True
    assert _is_safe_excel_formula('=HYPERLINK("https://evil")') is False
    assert (time.perf_counter() - t0) < 0.2

    pdf_bytes = build_ic_memo_pdf(
        title="Covenant Monitor Δ Review",
        subtitle="Threshold ≥ 4.50x → Action",
        sections=[
            {"heading": "Summary", "bullets": ["Leverage Δ = +0.85x (−15 bps headroom) ≥ 4.50x → review"]}
        ],
        tables=[
            {
                "name": "Covenant Table",
                "columns": ["Issuer", "Facility Description", "Current", "Limit", "Status"],
                "rows": [
                    [
                        "Northwind Industrial Holdings LLC",
                        "Senior Secured Term Loan B Tranche 2029",
                        "5.25x",
                        "<= 4.50x",
                        "BREACH",
                    ]
                ],
            }
        ],
        provenance=DeliverableProvenance(space_id="sp_1", epoch=1, task_id="t_pass2", root_task_id="t_pass2"),
    )
    raw_text = pdf_bytes.decode("latin-1")
    assert "BREACH" in raw_text
    assert ">=" in raw_text and "->" in raw_text and "Delta" in raw_text
    assert "(?" not in raw_text and " ? " not in raw_text


async def test_outer_dlp_scan_multipart_gzip_and_office_epoch_bounds(core, stack, world, task):
    """Opus 5.6 port audit regressions:
    1. Outer raw bytes + multi-part gzip members + tar appended/PAX keys are ALWAYS caught by _scan_payload.
    2. Private-room joined_epoch bounds block office_inspect, office_export_html, and office_mutate on pre-join artifacts."""
    import bz2
    import gzip
    import io
    import lzma
    import tarfile

    from sandbox_mcp.export_checks.payload_scan import _scan_payload
    from sandbox_mcp.export_checks.workspace_archives import _scan_tar_gz
    from sandbox_mcp.office.docx.creating import create_docx
    from sandbox_mcp.office.provenance import DeliverableProvenance

    fake_key = b"AKIAIOSFODNN7EXAMPLE"
    benign = b"benign financial text\n"

    assert _scan_payload(gzip.compress(benign) + fake_key) is not None
    assert _scan_payload(bz2.compress(benign) + fake_key) is not None
    assert _scan_payload(lzma.compress(benign) + fake_key) is not None

    tar_buf = io.BytesIO()
    with tarfile.open(fileobj=tar_buf, mode="w:") as tf:
        ti = tarfile.TarInfo("clean.txt")
        ti.size = len(benign)
        tf.addfile(ti, io.BytesIO(benign))
    assert _scan_payload(tar_buf.getvalue() + fake_key) is not None

    multipart_gz = gzip.compress(benign) + gzip.compress(b"second part " + fake_key)
    assert _scan_payload(multipart_gz) is not None

    snap_buf = io.BytesIO()
    with tarfile.open(fileobj=snap_buf, mode="w:gz") as tf:
        payload_gz = gzip.compress(benign) + fake_key
        ti = tarfile.TarInfo("sneaky.gz")
        ti.size = len(payload_gz)
        tf.addfile(ti, io.BytesIO(payload_gz))
    assert _scan_tar_gz(snap_buf.getvalue()) is not None

    assert _scan_payload(gzip.compress(benign)) is None
    assert _scan_payload(gzip.compress(benign) + gzip.compress(b"part two clean")) is None
    assert _scan_payload(bz2.compress(benign)) is None
    assert _scan_payload(lzma.compress(benign)) is None

    import time

    for tricky_xml in (
        b"EBITDA < 5 isn't met: AKIA<b></b>IOSFODNN7EXAMPLE",
        b'<b title=">"></b>AKIA<b title=">"></b>IOSFODNN7EXAMPLE',
        b"AKIA<!-- > -->IOSFODNN7EXAMPLE",
    ):
        assert _scan_payload(tricky_xml) is not None, f"DLP missed {tricky_xml!r}"

    t_j = time.monotonic()
    assert _scan_payload(b"eyJ" * 85_000) is None
    assert (time.monotonic() - t_j) < 0.5
    assert _scan_payload(b"prefix eyJhbGciOiJFUzI1NiJ9.eyJzdWIiOiJhbmEifQ.sig_0123456789abcd") is not None

    s = stack["session"].url
    ep_room = core.post(
        f"{s}/v1/spaces",
        json={"kind": "private", "name": "Office Epoch Room", "created_by": "ana", "members": []},
    ).json()["space_id"]
    docx_bytes, _ = create_docx(
        title="Pre-Join Deal Memo",
        sections=[{"heading": "Terms", "text": "Confidential epoch 1 terms."}],
        provenance=DeliverableProvenance(space_id=ep_room, epoch=1, task_id="t_ep1", root_task_id="t_ep1"),
    )
    art_ep1 = await artifact(core, stack, ep_room, 1, [world["credit"]], "prejoin.docx", docx_bytes)
    core.post(
        f"{s}/v1/spaces/{ep_room}/members", json={"principal_id": "ben", "added_by": "ana"}
    ).raise_for_status()
    t_ben = core.post(
        f"{s}/v1/tasks", json={"space_id": ep_room, "requested_by": "ben", "agent_role": "analyst"}
    ).json()["task_id"]
    for tool_name, tool_args in [
        ("office_inspect", {"artifact_id": art_ep1}),
        ("office_export_html", {"artifact_id": art_ep1, "output_format": "markdown"}),
        (
            "office_mutate",
            {
                "artifact_id": art_ep1,
                "output_path": "out.docx",
                "operations": [{"op": "append_paragraph", "text": "x"}],
                "export_artifact": False,
            },
        ),
    ]:
        res = await tool(core, stack, t_ben, tool_name, tool_args)
        assert res.is_error, f"{tool_name} must refuse pre-join private-room artifact {art_ep1}!"
