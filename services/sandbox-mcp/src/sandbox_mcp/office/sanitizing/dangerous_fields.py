from __future__ import annotations

from typing import Any

from lxml import etree as LET

from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri
from sandbox_mcp.office.sanitizing.word_fields import _is_dangerous_word_field
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes


def _is_wordml_node(el: LET._Element) -> bool:
    uri = _ns_uri(el.tag).lower()
    return "wordprocessingml" in uri


def _neutralize_dangerous_word_fields(xml_bytes: bytes) -> tuple[bytes | None, int]:
    """Strip DDE/DDEAUTO/INCLUDEPICTURE/INCLUDETEXT/LINK/IMPORT/unsafe-HYPERLINK fields from ANY Word XML
    part (Transitional OR ISO-Strict namespaces), including complex fields nested inside inline wrappers
    such as `w:ins`, `w:smartTag`, `w:sdt`, or `w:hyperlink` (M6, N5, B1, B2)."""
    try:
        root = _parse_xml(xml_bytes)
    except Exception:
        return None, 0
    if not any(_is_wordml_node(el) for el in (root, *list(root)[:4])):
        return None, 0

    removed_count = 0
    for el in list(root.iter()):
        if _local_name(el.tag) == "fldSimple" and _is_wordml_node(el):
            instr = ""
            for ak, av in el.attrib.items():
                if _local_name(ak) == "instr":
                    instr = av or ""
                    break
            if _is_dangerous_word_field(instr):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                    removed_count += 1

    def _enclosing_run(node: LET._Element, stop_at: LET._Element) -> LET._Element:
        cur = node
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) == "r" and _is_wordml_node(cur):
                return cur
            cur = cur.getparent()
        return node

    def _is_inside_word_ins(node: LET._Element, stop_at: LET._Element) -> bool:
        cur = node.getparent()
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) in ("ins", "moveTo") and _is_wordml_node(cur):
                return True
            cur = cur.getparent()
        return False

    def _is_inside_word_del(node: LET._Element, stop_at: LET._Element) -> bool:
        cur = node.getparent()
        while cur is not None and cur is not stop_at:
            if _local_name(cur.tag) in ("del", "moveFrom") and _is_wordml_node(cur):
                return True
            cur = cur.getparent()
        return False

    for p in list(root.iter()):
        if _local_name(p.tag) != "p" or not _is_wordml_node(p):
            continue
        stack: list[list[Any]] = []
        to_remove: list[LET._Element] = []
        for node in p.iter():
            if node is p or not _is_wordml_node(node):
                continue
            loc = _local_name(node.tag)
            if loc == "fldChar":
                ftype = ""
                for ak, av in node.attrib.items():
                    if _local_name(ak) == "fldCharType":
                        ftype = av or ""
                        break
                run_el = _enclosing_run(node, p)
                if ftype == "begin":
                    if stack and not stack[-1][4]:
                        stack[-1][5] = True
                    stack.append([[], [], [], [run_el], False, False])
                elif ftype == "separate" and stack:
                    if not _is_inside_word_del(node, p) and not _is_inside_word_ins(node, p):
                        stack[-1][4] = True
                    stack[-1][3].append(run_el)
                elif ftype == "end" and stack:
                    acc_p, rej_p, all_p, field_runs, _sep, nested_in_instr = stack.pop()
                    field_runs.append(run_el)
                    if (
                        nested_in_instr
                        or _is_dangerous_word_field("".join(acc_p))
                        or _is_dangerous_word_field("".join(rej_p))
                        or _is_dangerous_word_field("".join(all_p))
                    ):
                        to_remove.extend(field_runs)
                        removed_count += 1
                    elif stack:
                        stack[-1][3].extend(field_runs)
                elif stack:
                    stack[-1][3].append(run_el)
            elif loc in ("instrText", "delInstrText"):
                run_el = _enclosing_run(node, p)
                txt = node.text or ""
                if stack:
                    stack[-1][2].append(txt)
                    is_del = loc == "delInstrText" or _is_inside_word_del(node, p)
                    is_ins = _is_inside_word_ins(node, p)
                    if not is_del:
                        stack[-1][0].append(txt)
                    if not is_ins:
                        stack[-1][1].append(txt)
                    stack[-1][3].append(run_el)
                elif _is_dangerous_word_field(txt):
                    to_remove.append(run_el)
                    removed_count += 1
            elif loc == "r" and stack:
                stack[-1][3].append(node)
        for acc_p, rej_p, all_p, field_runs, _sep, nested_in_instr in stack:
            if (
                nested_in_instr
                or _is_dangerous_word_field("".join(acc_p))
                or _is_dangerous_word_field("".join(rej_p))
                or _is_dangerous_word_field("".join(all_p))
            ):
                to_remove.extend(field_runs)
                removed_count += 1
        seen_rm: set[int] = set()
        for el in to_remove:
            if id(el) in seen_rm:
                continue
            seen_rm.add(id(el))
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    return (_to_xml_bytes(root) if removed_count else None), removed_count
