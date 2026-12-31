from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.docx.elements import _w_el
from sandbox_mcp.office.docx.inspecting import _body_index_from_block_id, _verify_docx_block_match
from sandbox_mcp.office.xml_basics import strip_xml_ctrl
from sandbox_mcp.office.xml_names import _NS_W, _NS_XML


def _direct_word_text_segments(p: LET._Element) -> list[tuple[LET._Element, LET._Element]]:
    """Return `(w:r, w:t)` pairs directly inside a paragraph (skipping hyperlinks, drawings, fields, w:del) (H6)."""
    segs: list[tuple[LET._Element, LET._Element]] = []
    for ch in p:
        if ch.tag != f"{{{_NS_W}}}r":
            continue
        if ch.find(f"{{{_NS_W}}}drawing") is not None or ch.find(f"{{{_NS_W}}}fldChar") is not None:
            continue
        for t_el in ch.findall(f"{{{_NS_W}}}t"):
            segs.append((ch, t_el))
    return segs


def _splice_word_paragraph_replace(p: LET._Element, find_s: str, repl_s: str) -> int:
    """Run-level text replacement preserving hyperlinks, inline images, drawings, comments, fields & formatting (H6)."""
    replacements = 0
    search_from = 0
    while True:
        segs = _direct_word_text_segments(p)
        if not segs:
            break
        spans: list[tuple[int, int, LET._Element, LET._Element, str]] = []
        pos = 0
        for r_el, t_el in segs:
            txt = t_el.text or ""
            spans.append((pos, pos + len(txt), r_el, t_el, txt))
            pos += len(txt)
        full = "".join(s[4] for s in spans)
        hit = full.find(find_s, search_from)
        if hit < 0:
            break
        hit_end = hit + len(find_s)
        first_applied = False
        for s_start, s_end, _, t_el, txt in spans:
            if s_end <= hit or s_start >= hit_end:
                continue
            local_start = max(0, hit - s_start)
            local_end = min(len(txt), hit_end - s_start)
            if not first_applied:
                new_txt = txt[:local_start] + repl_s + txt[local_end:]
                first_applied = True
            else:
                new_txt = txt[:local_start] + txt[local_end:]
            t_el.text = new_txt
            t_el.set(f"{{{_NS_XML}}}space", "preserve")
        search_from = hit + len(repl_s)
        replacements += 1
        if find_s == repl_s or replacements > 1_000:
            break
    return replacements


def _splice_word_tracked_deletion(
    p: LET._Element, find_s: str, rev_id: int, author: str, date_iso: str
) -> bool:
    """Splice a tracked `<w:del>` ONLY across overlapping runs, preserving hyperlinks, images, and formatting (H6)."""
    segs = _direct_word_text_segments(p)
    spans: list[tuple[int, int, LET._Element, LET._Element, str]] = []
    pos = 0
    for r_el, t_el in segs:
        txt = t_el.text or ""
        spans.append((pos, pos + len(txt), r_el, t_el, txt))
        pos += len(txt)
    full = "".join(s[4] for s in spans)
    hit = full.find(find_s)
    if hit < 0:
        return False
    hit_end = hit + len(find_s)

    overlapping = [s for s in spans if not (s[1] <= hit or s[0] >= hit_end)]
    if not overlapping:
        return False

    first_s, _first_e, first_r, first_t, first_txt = overlapping[0]
    prefix = first_txt[: max(0, hit - first_s)]
    first_rpr = first_r.find(f"{{{_NS_W}}}rPr")

    last_s, _last_e, last_r, last_t, last_txt = overlapping[-1]
    suffix = last_txt[min(len(last_txt), hit_end - last_s) :]

    del_el = _w_el(
        "del",
        {
            f"{{{_NS_W}}}id": str(rev_id),
            f"{{{_NS_W}}}author": strip_xml_ctrl(author),
            f"{{{_NS_W}}}date": date_iso,
        },
    )
    r_d = LET.SubElement(del_el, f"{{{_NS_W}}}r")
    if first_rpr is not None:
        r_d.append(LET.fromstring(LET.tostring(first_rpr)))
    dt = LET.SubElement(r_d, f"{{{_NS_W}}}delText", {f"{{{_NS_XML}}}space": "preserve"})
    dt.text = strip_xml_ctrl(find_s)

    insert_idx = p.index(first_r)
    if first_r is last_r:
        first_t.text = prefix
        first_t.set(f"{{{_NS_XML}}}space", "preserve")
        p.insert(insert_idx + 1, del_el)
        if suffix:
            after_r = _w_el("r")
            if first_rpr is not None:
                after_r.append(LET.fromstring(LET.tostring(first_rpr)))
            after_t = LET.SubElement(after_r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
            after_t.text = suffix
            p.insert(insert_idx + 2, after_r)
    else:
        first_t.text = prefix
        first_t.set(f"{{{_NS_XML}}}space", "preserve")
        p.insert(insert_idx + 1, del_el)
        for _, _, _, mid_t, _ in overlapping[1:-1]:
            mid_t.text = ""
        last_t.text = suffix
        last_t.set(f"{{{_NS_XML}}}space", "preserve")
    return True


def _replace_word_paragraph_full(p: LET._Element, new_text: str) -> None:
    """Replace a paragraph's text while preserving `w:pPr`, comment range anchors, and first run `w:rPr`."""
    keep_tags = {
        f"{{{_NS_W}}}pPr",
        f"{{{_NS_W}}}commentRangeStart",
        f"{{{_NS_W}}}commentRangeEnd",
        f"{{{_NS_W}}}bookmarkStart",
        f"{{{_NS_W}}}bookmarkEnd",
    }
    first_r = p.find(f"{{{_NS_W}}}r")
    saved_rpr = first_r.find(f"{{{_NS_W}}}rPr") if first_r is not None else None
    comment_ref_runs = [
        ch for ch in p if ch.tag == f"{{{_NS_W}}}r" and ch.find(f"{{{_NS_W}}}commentReference") is not None
    ]
    for child in list(p):
        if child.tag not in keep_tags and child not in comment_ref_runs:
            p.remove(child)
    r = _w_el("r")
    if saved_rpr is not None:
        r.append(LET.fromstring(LET.tostring(saved_rpr)))
    t = LET.SubElement(r, f"{{{_NS_W}}}t", {f"{{{_NS_XML}}}space": "preserve"})
    t.text = strip_xml_ctrl(new_text)
    ins_pos = 0
    for idx_c, ch in enumerate(p):
        if ch.tag in (f"{{{_NS_W}}}pPr", f"{{{_NS_W}}}commentRangeStart", f"{{{_NS_W}}}bookmarkStart"):
            ins_pos = idx_c + 1
    p.insert(ins_pos, r)


def _insert_body_element(
    body: LET._Element, el: LET._Element, anchor: tuple[LET._Element, bool] | None = None
) -> None:
    if anchor is not None:
        ref_el, after = anchor
        parent = ref_el.getparent()
        if parent is None:
            raise ValueError("insertion anchor was removed by an earlier operation")
        pos = parent.index(ref_el) + (1 if after else 0)
        parent.insert(pos, el)
        return
    sect_pr = body.find(f"{{{_NS_W}}}sectPr")
    if sect_pr is not None:
        body.insert(body.index(sect_pr), el)
    else:
        body.append(el)


def _resolve_initial_docx_target(
    blocks: list[LET._Element],
    op_spec: dict[str, Any],
    block_id_map: dict[str, dict[str, Any]] | None = None,
    body_idx_map: dict[int, dict[str, Any]] | None = None,
) -> tuple[int, LET._Element]:
    if op_spec.get("block_id"):
        bid = str(op_spec["block_id"])
        b_idx = _body_index_from_block_id(bid)
        if b_idx is None or b_idx < 0 or b_idx >= len(blocks):
            raise ValueError("target block_id not found")
        target = blocks[b_idx]
        if block_id_map and bid in block_id_map:
            _verify_docx_block_match(target, block_id_map[bid])
        return b_idx, target
    if "body_index" in op_spec and op_spec["body_index"] is not None:
        b_idx = int(op_spec["body_index"])
        if b_idx < 0 or b_idx >= len(blocks):
            raise ValueError("target body_index out of range")
        target = blocks[b_idx]
        if body_idx_map and b_idx in body_idx_map:
            _verify_docx_block_match(target, body_idx_map[b_idx])
        return b_idx, target
    if "paragraph_index" in op_spec and op_spec["paragraph_index"] is not None:
        p_idx = int(op_spec["paragraph_index"])
        paras = [(i, el) for i, el in enumerate(blocks) if el.tag == f"{{{_NS_W}}}p"]
        if p_idx < 0 or p_idx >= len(paras):
            raise ValueError("target paragraph_index out of range")
        return paras[p_idx]
    raise ValueError("operation requires block_id, body_index, or paragraph_index")
