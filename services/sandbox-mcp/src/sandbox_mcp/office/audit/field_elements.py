from __future__ import annotations

from typing import Any

from sandbox_mcp.office.audit.limits import (
    _MAX_FORMULA_TEXT_LEN,
    _MAX_WORD_FIELD_CHUNKS,
    _MAX_WORD_FIELD_NESTING,
)
from sandbox_mcp.office.sanitizing.relationships import _local_name, _ns_uri
from sandbox_mcp.office.sanitizing.word_fields import _is_dangerous_word_field


def _check_simple_field(
    pname: str,
    word_ins_depth,
    word_del_depth,
    word_p_stacks: list[list[list[Any]]],
    el,
    loc,
    _record_violation,
) -> None:
    if loc == "fldSimple":
        for ak, av in el.attrib.items():
            if _local_name(ak) == "instr" and _is_dangerous_word_field(av or ""):
                _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
    elif loc == "fldChar" and word_p_stacks:
        stack = word_p_stacks[-1]
        ftype = ""
        for ak, av in el.attrib.items():
            if _local_name(ak) == "fldCharType":
                a_uri_w = _ns_uri(ak).lower()
                if not ftype or "wordprocessingml" in a_uri_w:
                    ftype = av or ""
        if ftype == "begin":
            if stack and not stack[-1][3]:
                stack[-1][4] = True
            if len(stack) >= _MAX_WORD_FIELD_NESTING:
                _record_violation(
                    {
                        "kind": "word_field",
                        "part": pname,
                        "reason": "excessive nested Word fields",
                    }
                )
            stack.append([[], [], [], False, False, 0, 0])
        elif ftype == "separate" and stack:
            if word_del_depth == 0 and word_ins_depth == 0:
                stack[-1][3] = True
        elif ftype == "end" and stack:
            acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt = stack.pop()
            if (
                nested_in_instr
                or _is_dangerous_word_field("".join(acc_p))
                or _is_dangerous_word_field("".join(rej_p))
                or _is_dangerous_word_field("".join(all_p))
            ):
                _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})


def _collect_field_instructions(
    pname: str,
    word_ins_depth,
    word_del_depth,
    word_p_stacks: list[list[list[Any]]],
    el,
    loc,
    _record_violation,
):
    if loc in ("instrText", "delInstrText"):
        txt = "".join(el.itertext())
        if len(txt) > _MAX_FORMULA_TEXT_LEN:
            _record_violation({"kind": "word_field", "part": pname, "reason": "oversized Word field"})
        if word_p_stacks and word_p_stacks[-1]:
            top = word_p_stacks[-1][-1]
            top[5] += len(txt)
            top[6] += 1
            if top[5] > _MAX_FORMULA_TEXT_LEN or top[6] > _MAX_WORD_FIELD_CHUNKS:
                _record_violation({"kind": "word_field", "part": pname, "reason": "oversized Word field"})
            if txt:
                top[2].append(txt)
                if loc != "delInstrText" and word_del_depth == 0:
                    top[0].append(txt)
                if word_ins_depth == 0:
                    top[1].append(txt)
        elif _is_dangerous_word_field(txt):
            _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
    elif loc in ("ins", "moveTo") and word_ins_depth > 0:
        word_ins_depth -= 1
    elif loc in ("del", "moveFrom") and word_del_depth > 0:
        word_del_depth -= 1
    elif loc == "p" and word_p_stacks:
        stack = word_p_stacks.pop()
        for acc_p, rej_p, all_p, _sep, nested_in_instr, _len, _cnt in stack:
            if (
                nested_in_instr
                or _is_dangerous_word_field("".join(acc_p))
                or _is_dangerous_word_field("".join(rej_p))
                or _is_dangerous_word_field("".join(all_p))
            ):
                _record_violation({"kind": "word_field", "part": pname, "reason": "disallowed Word field"})
    return word_ins_depth, word_del_depth
