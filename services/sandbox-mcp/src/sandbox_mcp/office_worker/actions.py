from __future__ import annotations

import base64
from typing import Any

from sandbox_mcp.office.any_format import export_office_content, inspect_office
from sandbox_mcp.office.docx.creating import create_docx
from sandbox_mcp.office.docx.editing import mutate_docx
from sandbox_mcp.office.pptx.creating import create_pptx
from sandbox_mcp.office.pptx.editing import mutate_pptx
from sandbox_mcp.office.pptx.previewing import inspect_pptx_template_bytes, preview_pptx_slides
from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.sanitizing.package import detect_office_family
from sandbox_mcp.office.xlsx.creating import create_xlsx
from sandbox_mcp.office.xlsx.editing import mutate_xlsx


def _prov_from_dict(d: dict[str, Any] | None) -> DeliverableProvenance | None:
    if not d:
        return None
    return DeliverableProvenance(
        space_id=str(d["space_id"]),
        epoch=int(d["epoch"]),
        task_id=str(d["task_id"]),
        root_task_id=str(d["root_task_id"]),
        sources=list(d.get("sources") or []),
        generated_at=str(d.get("generated_at") or "2026-01-01T00:00:00Z"),
    )


def _dispatch(req: dict[str, Any]) -> dict[str, Any]:
    action = str(req["action"])
    params = dict(req.get("params") or {})
    raw_b64 = req.get("data_b64")
    data = base64.b64decode(raw_b64) if raw_b64 is not None else b""
    prov = _prov_from_dict(req.get("provenance"))

    if action == "inspect":
        return {"ok": True, "result": inspect_office(data, **params)}

    if action == "inspect_pptx_template":
        return {"ok": True, "result": inspect_pptx_template_bytes(data, **params)}

    if action == "preview_slides":
        return {"ok": True, "result": preview_pptx_slides(data, **params)}

    if action == "export_content":
        return {"ok": True, "result": export_office_content(data, **params)}

    if action == "create":
        if prov is None:
            raise ValueError("missing provenance")
        fmt = str(params.pop("format")).lower()
        if fmt == "xlsx":
            out_bytes, meta = create_xlsx(provenance=prov, **params)
        elif fmt == "docx":
            out_bytes, meta = create_docx(provenance=prov, **params)
        elif fmt == "pptx":
            raw_blobs = params.pop("asset_blobs_b64", None)
            blob_map: dict[str, bytes] = (
                {str(k): base64.b64decode(v) for k, v in raw_blobs.items()}
                if isinstance(raw_blobs, dict)
                else {}
            )
            tpl_b64 = params.pop("template_b64", None)
            tpl_key = params.pop("template_key", None)
            if tpl_key is not None and str(tpl_key) in blob_map:
                params["template_bytes"] = blob_map[str(tpl_key)]
            elif tpl_b64 is not None:
                params["template_bytes"] = base64.b64decode(tpl_b64)
            logo_b64 = params.pop("logo_b64", None)
            logo_key = params.pop("logo_key", None)
            if logo_key is not None and str(logo_key) in blob_map:
                params["logo_bytes"] = blob_map[str(logo_key)]
            elif logo_b64 is not None:
                params["logo_bytes"] = base64.b64decode(logo_b64)
            logo_dark_b64 = params.pop("logo_dark_b64", None)
            logo_dark_key = params.pop("logo_dark_key", None)
            if logo_dark_key is not None and str(logo_dark_key) in blob_map:
                params["logo_dark_bytes"] = blob_map[str(logo_dark_key)]
            elif logo_dark_b64 is not None:
                params["logo_dark_bytes"] = base64.b64decode(logo_dark_b64)
            simg_keys = params.pop("slide_image_keys", None)
            simgs_b64 = params.pop("slide_images_b64", None)
            if isinstance(simg_keys, dict):
                params["slide_images"] = {
                    int(k): blob_map[str(v)] for k, v in simg_keys.items() if str(v) in blob_map
                }
            elif isinstance(simgs_b64, dict):
                params["slide_images"] = {int(k): base64.b64decode(v) for k, v in simgs_b64.items()}
            cfont_keys = params.pop("custom_font_keys", None)
            cfonts_b64 = params.pop("custom_fonts_b64", None)
            if isinstance(cfont_keys, list):
                params["custom_fonts"] = [
                    (str(fn), blob_map[str(fk)]) for fn, fk in cfont_keys if str(fk) in blob_map
                ]
            elif isinstance(cfonts_b64, list):
                params["custom_fonts"] = [(str(fn), base64.b64decode(fb)) for fn, fb in cfonts_b64]
            out_bytes, meta = create_pptx(provenance=prov, **params)
        else:
            raise ValueError("unsupported format")
        return {
            "ok": True,
            "data_b64": base64.b64encode(out_bytes).decode("ascii"),
            "meta": meta,
            "format": fmt,
        }

    if action == "mutate":
        filename = params.pop("filename", None)
        raw_blobs = params.pop("asset_blobs_b64", None)
        blob_map: dict[str, bytes] = (
            {str(k): base64.b64decode(v) for k, v in raw_blobs.items()} if isinstance(raw_blobs, dict) else {}
        )
        pack_tpl_key = params.pop("pack_template_key", None)
        if pack_tpl_key is not None and str(pack_tpl_key) in blob_map:
            params["pack_template_bytes"] = blob_map[str(pack_tpl_key)]
        if blob_map and isinstance(params.get("operations"), list):
            hydrated_ops = []
            for op_item in params["operations"]:
                if isinstance(op_item, dict) and "image_key" in op_item:
                    op_copy = dict(op_item)
                    ik = str(op_copy.pop("image_key"))
                    if ik in blob_map:
                        op_copy["image_bytes"] = blob_map[ik]
                    hydrated_ops.append(op_copy)
                else:
                    hydrated_ops.append(op_item)
            params["operations"] = hydrated_ops
        family = detect_office_family(data, filename)
        if family == "excel":
            params.pop("pack_template_bytes", None)
            out_bytes, meta = mutate_xlsx(data, provenance=prov, **params)
            fmt = "xlsx"
        elif family == "word":
            params.pop("pack_template_bytes", None)
            out_bytes, meta = mutate_docx(data, provenance=prov, **params)
            fmt = "docx"
        else:
            out_bytes, meta = mutate_pptx(data, provenance=prov, **params)
            fmt = "pptx"
        return {
            "ok": True,
            "data_b64": base64.b64encode(out_bytes).decode("ascii"),
            "meta": meta,
            "format": fmt,
        }

    raise ValueError("unknown worker action")
