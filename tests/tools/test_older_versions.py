from __future__ import annotations

from conclave_mcp_kit import ArtifactStore

from tests.tools.helpers import payload, text, tool


async def test_an_edit_of_an_older_version_never_replaces_what_somebody_saved_since(
    core, stack, world, task, monkeypatch
):
    """CC-2: "Revise with agent" on v1 of a Word file used to save v3 without what a person had put in v2."""
    import os
    from pathlib import Path

    from conclave_mcp_kit import CoreClient

    s, t = stack["session"].url, task(space="personal_ana")

    def edit(target, find, replace, **more):
        ops = [{"op": "replace_text", "find": find, "replace": replace}]
        return tool(core, stack, t, "office_mutate", {**target, "operations": ops, **more})

    def stored() -> int:
        return len(
            list(
                Path(os.environ["CONCLAVE_ARTIFACT_BASE"].removeprefix("file://")).glob(
                    "personal_ana/**/*newer.docx"
                )
            )
        )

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

    made = await tool(
        core,
        stack,
        t,
        "office_create",
        {
            "format": "docx",
            "path": "memos/newer.docx",
            "title": "Memo",
            "sections": [{"heading": "Summary", "text": "Exposure is $15M. Outlook stable."}],
        },
    )
    assert not made.is_error, text(made)
    v1 = payload(made)["artifact_id"]
    hers = await edit(
        {"path": "memos/newer.docx"},
        "Outlook stable",
        "Outlook negative",
        output_path="hers.docx",
        artifact_name="hers.docx",
    )
    assert not hers.is_error, text(hers)
    v2 = await by_ana(v1, await ArtifactStore().get(record(payload(hers)["artifact_id"])["uri"]))

    before = stored()
    old = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="memos/newer.docx")
    assert old.is_error and "Somebody saved version 2" in text(old) and v2 in text(old), text(old)
    assert "409" not in text(old) and stored() == before
    kept = await tool(core, stack, t, "office_export_html", {"path": "memos/newer.docx"})
    assert "$15M" in payload(kept)["content"] and "$18M" not in payload(kept)["content"]

    ask = CoreClient.artifact
    with monkeypatch.context() as m:
        m.setattr(
            CoreClient,
            "artifact",
            lambda self, aid, *, task_id=None, to_revise=False: ask(self, aid, task_id=task_id),
        )
        late = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="late/newer.docx")
    assert late.is_error and "Somebody saved version 2" in text(late) and "409" not in text(late), text(late)

    new = await edit({"artifact_id": v2}, "$15M", "$18M")
    assert not new.is_error, text(new)
    v3 = payload(new)["artifact_id"]
    shown = payload(await tool(core, stack, t, "office_export_html", {"artifact_id": v3}))["content"]
    assert "$18M" in shown and "Outlook negative" in shown
    by_id = await edit({"artifact_id": v3}, "$18M", "$19M")
    by_path = await edit({"path": "mutated/newer.docx"}, "$19M", "$20M")
    assert [record(payload(r)["artifact_id"])["version"] for r in (new, by_id, by_path)] == [3, 4, 5]

    draft = await edit({"artifact_id": v1}, "$15M", "$18M", output_path="draft.docx", export_artifact=False)
    assert not draft.is_error, text(draft)
