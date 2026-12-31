from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.pptx.pictures import _replace_slide_picture
from sandbox_mcp.office.pptx.shape_text import _autofit_edited_pptx_shape, _shape_text_snapshot
from sandbox_mcp.office.pptx.text_edits import _pptx_replace_txbody, _splice_pptx_paragraph_replace
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_A, _NS_P


def _apply_shape_and_table_updates(
    parts: dict[str, bytes],
    slide_part: str,
    shape_updates: Any,
    table_updates: Any,
    report: dict[str, Any],
    root,
    slide_w,
    slide_h,
    changed,
    edited_shapes: dict[LET._Element, list[str]],
) -> None:
    if isinstance(shape_updates, list):
        for su in shape_updates:
            if not isinstance(su, dict):
                continue
            src_id = str(su["source_id"]) if su.get("source_id") is not None else None
            sname = str(su["shape_name"]) if su.get("shape_name") is not None else None
            target_sp = None
            for sp in root.findall(f".//{{{_NS_P}}}sp"):
                cnv = sp.find(f".//{{{_NS_P}}}cNvPr")
                if cnv is None:
                    continue
                if src_id is not None and cnv.get("id") == src_id:
                    target_sp = sp
                    break
                if sname is not None and cnv.get("name") == sname:
                    target_sp = sp
                    break
            if target_sp is None:
                report["missed_shapes"].append(str(sname or src_id or "unknown")[:80])
                continue
            if target_sp not in edited_shapes:
                edited_shapes[target_sp] = _shape_text_snapshot(target_sp)
            txbody = target_sp.find(f"{{{_NS_P}}}txBody")
            if txbody is None:
                txbody = LET.Element(f"{{{_NS_P}}}txBody")
                ext_lst = target_sp.find(f"{{{_NS_P}}}extLst")
                if ext_lst is not None:
                    target_sp.insert(target_sp.index(ext_lst), txbody)
                else:
                    target_sp.append(txbody)
            if isinstance(su.get("paragraphs"), list):
                paras = [str(x) for x in su["paragraphs"]]
            else:
                paras = str(su.get("text") or "").splitlines() or [""]
            _pptx_replace_txbody(txbody, paras)
            report["shape_updates_applied"] += 1
            changed = True

    for sp_el, orig_p in edited_shapes.items():
        if _autofit_edited_pptx_shape(
            sp_el, orig_paras=orig_p, slide_root=root, slide_w=slide_w, slide_h=slide_h
        ):
            report["shapes_autofitted"] += 1
            changed = True

    if isinstance(table_updates, list):
        tbls = root.findall(f".//{{{_NS_A}}}tbl")
        for tu in table_updates:
            if not isinstance(tu, dict):
                continue
            ti = int(tu.get("table_index", 0))
            ri, ci = int(tu.get("row", -1)), int(tu.get("col", -1))
            if not (0 <= ti < len(tbls)):
                report["missed_tables"].append(f"table[{ti}]")
                continue
            trs = tbls[ti].findall(f"{{{_NS_A}}}tr")
            if not (0 <= ri < len(trs)):
                report["missed_tables"].append(f"table[{ti}][{ri},{ci}]")
                continue
            tcs = trs[ri].findall(f"{{{_NS_A}}}tc")
            if not (0 <= ci < len(tcs)):
                report["missed_tables"].append(f"table[{ti}][{ri},{ci}]")
                continue
            tc = tcs[ci]
            txbody = tc.find(f"{{{_NS_A}}}txBody")
            if txbody is None:
                txbody = LET.Element(f"{{{_NS_A}}}txBody")
                tc.insert(0, txbody)
            _pptx_replace_txbody(txbody, [str(tu.get("text", ""))])
            report["table_updates_applied"] += 1
            changed = True

    if changed:
        parts[slide_part] = _to_xml_bytes(root)


def _apply_inline_slide_edits(
    parts: dict[str, bytes],
    slide_part: str,
    *,
    replacements: Any = None,
    shape_updates: Any = None,
    table_updates: Any = None,
    replace_image_bytes: bytes | None = None,
) -> dict[str, Any]:
    """Apply text replacements, shape updates, table updates, and optional image swap directly on `slide_part`.
    Automatically scales down explicit font sizes on edited shapes when replacement text would overflow their box
    or collide with adjacent text. Returns applied counts and missed targets (M9)."""
    report: dict[str, Any] = {
        "replacements_applied": 0,
        "missed_replacements": [],
        "shape_updates_applied": 0,
        "missed_shapes": [],
        "table_updates_applied": 0,
        "missed_tables": [],
        "image_replaced": False,
        "shapes_autofitted": 0,
    }
    if slide_part not in parts:
        return report
    root = _parse_xml(parts[slide_part])
    slide_w, slide_h = 12_192_000, 6_858_000
    if "ppt/presentation.xml" in parts:
        try:
            sld_sz = _parse_xml(parts["ppt/presentation.xml"]).find(f"{{{_NS_P}}}sldSz")
            if sld_sz is not None:
                slide_w = int(sld_sz.get("cx", str(slide_w)))
                slide_h = int(sld_sz.get("cy", str(slide_h)))
        except Exception:
            pass
    changed = False
    edited_shapes: dict[LET._Element, list[str]] = {}

    rep_items: list[tuple[str, str, str | None]] = []
    if isinstance(replacements, dict):
        for k, v in replacements.items():
            if str(k):
                rep_items.append((str(k), strip_xml_ctrl(v), None))
    elif isinstance(replacements, list):
        for item in replacements:
            if isinstance(item, dict) and str(item.get("find") or ""):
                sid = str(item["source_id"]) if item.get("source_id") is not None else None
                rep_items.append((str(item["find"]), strip_xml_ctrl(item.get("replace", "")), sid))

    for find_s, repl_s, src_filter in rep_items:
        if src_filter is not None:
            containers = [
                node
                for node in (root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame"))
                if (cnv := node.find(f".//{{{_NS_P}}}cNvPr")) is not None and cnv.get("id") == src_filter
            ]
        else:
            containers = root.findall(f".//{{{_NS_P}}}sp") + root.findall(f".//{{{_NS_P}}}graphicFrame")
        hits_this = 0
        for cont in containers:
            snap_before = _shape_text_snapshot(cont) if cont.tag == f"{{{_NS_P}}}sp" else None
            cont_hits = 0
            for p_el in cont.findall(f".//{{{_NS_A}}}p"):
                cnt = _splice_pptx_paragraph_replace(p_el, find_s, repl_s)
                if cnt > 0:
                    cont_hits += cnt
                    changed = True
            if cont_hits > 0:
                hits_this += cont_hits
                if snap_before is not None and cont not in edited_shapes:
                    edited_shapes[cont] = snap_before
        if hits_this > 0:
            report["replacements_applied"] += hits_this
        else:
            report["missed_replacements"].append(find_s[:80])

    _apply_shape_and_table_updates(
        parts,
        slide_part,
        shape_updates,
        table_updates,
        report,
        root,
        slide_w,
        slide_h,
        changed,
        edited_shapes,
    )

    if replace_image_bytes:
        _replace_slide_picture(parts, slide_part, replace_image_bytes, image_index=0)
        report["image_replaced"] = True

    return report
