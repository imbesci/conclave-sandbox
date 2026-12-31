from __future__ import annotations

from typing import Any

from sandbox_mcp.sandbox_helpers.formula_rules import (
    _ERROR_LITERAL_RE,
    _SPILL_CELL_REF_RE,
    _XLFN_IDENT_RE,
    _XLFN_PREFIX_FUNCS,
    _XLWS_PREFIX_FUNCS,
)


def _lex_formula_parts(body: str) -> list[tuple[str, str]]:
    """Tokenize an Excel formula body preserving exact whitespace/punctuation for safe AST-free rewrites."""
    toks: list[tuple[str, str]] = []
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch.isspace():
            j = i + 1
            while j < n and body[j].isspace():
                j += 1
            toks.append(("WS", body[i:j]))
            i = j
            continue
        if ch == '"':
            j = i + 1
            while j < n:
                if body[j] == '"':
                    if j + 1 < n and body[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            toks.append(("STRING", body[i : j + 1]))
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if body[j] == "'":
                    if j + 1 < n and body[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j + 1 < n and body[j + 1] == "!":
                toks.append(("SHEET", body[i : j + 2]))
                i = j + 2
            else:
                toks.append(("QUOTED", body[i : j + 1]))
                i = j + 1
            continue
        if ch == "[":
            j = i + 1
            depth = 1
            while j < n and depth > 0:
                c = body[j]
                if c == "'" and j + 1 < n and body[j + 1] in ("'", "[", "]", "#", "@"):
                    j += 2
                    continue
                if c == "[":
                    depth += 1
                elif c == "]":
                    depth -= 1
                j += 1
            toks.append(("STRUCT", body[i:j]))
            i = j
            continue
        if ch == "#":
            em = _ERROR_LITERAL_RE.match(body[i:])
            if em:
                toks.append(("ERROR", em.group(0)))
                i += len(em.group(0))
                continue
            toks.append(("HASH", "#"))
            i += 1
            continue
        m = _XLFN_IDENT_RE.match(body, i)
        if m:
            ident = m.group(0)
            end = m.end()
            if end < n and body[end] == "!":
                toks.append(("SHEET", ident + "!"))
                i = end + 1
            else:
                toks.append(("IDENT", ident))
                i = end
            continue
        toks.append(("PUNCT", ch))
        i += 1
    return toks


def _normalize_xlfn_formula(expr: str) -> str:
    """Normalize Excel 2013+/365 formulas into OOXML-compliant storage form:
    - Prefixes modern functions (`XLOOKUP`, `STDEV.S`, `FILTER`, `SORT`, etc.) with `_xlfn.` / `_xlfn._xlws.`
    - Converts spill-range refs (`B2#`, `'Sheet 1'!$B$2#`) into `_xlfn.ANCHORARRAY(...)`
    - Prefixes `LET(...)` local variables with `_xlpm.` on declarations and references (M-3, M-4)."""
    if not expr.startswith("="):
        return expr
    toks = _lex_formula_parts(expr[1:])
    n = len(toks)

    def _next_non_ws(idx: int) -> tuple[int, tuple[str, str]] | tuple[None, None]:
        k = idx + 1
        while k < n and toks[k][0] == "WS":
            k += 1
        return (k, toks[k]) if k < n else (None, None)

    def _prev_non_ws(idx: int) -> tuple[int, tuple[str, str]] | tuple[None, None]:
        k = idx - 1
        while k >= 0 and toks[k][0] == "WS":
            k -= 1
        return (k, toks[k]) if k >= 0 else (None, None)

    out: list[str] = ["="]
    call_stack: list[dict[str, Any]] = []
    pending_func: str | None = None
    i = 0
    while i < n:
        kind, text = toks[i]
        if kind == "SHEET":
            if (
                i + 2 < n
                and toks[i + 1][0] == "IDENT"
                and _SPILL_CELL_REF_RE.fullmatch(toks[i + 1][1])
                and toks[i + 2][0] == "HASH"
            ):
                out.append(f"_xlfn.ANCHORARRAY({text}{toks[i + 1][1]})")
                i += 3
                continue
            out.append(text)
            i += 1
            continue
        if kind == "IDENT":
            if _SPILL_CELL_REF_RE.fullmatch(text) and i + 1 < n and toks[i + 1][0] == "HASH":
                out.append(f"_xlfn.ANCHORARRAY({text})")
                i += 2
                continue
            _nk, ntok = _next_non_ws(i)
            if ntok is not None and ntok == ("PUNCT", "("):
                up = text.upper()
                base = up.removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
                if up in _XLWS_PREFIX_FUNCS:
                    out.append(f"_xlfn._xlws.{up}")
                elif up in _XLFN_PREFIX_FUNCS:
                    out.append(f"_xlfn.{up}")
                else:
                    out.append(text)
                pending_func = base
                i += 1
                continue
            _pk, ptok = _prev_non_ws(i)
            is_table_name = i + 1 < n and toks[i + 1][0] == "STRUCT"
            after_sheet = ptok is not None and ptok[0] == "SHEET"
            if not is_table_name and not after_sheet:
                low = text.lower()
                in_let_bind = (
                    bool(call_stack)
                    and call_stack[-1]["is_let"]
                    and call_stack[-1]["arg_idx"] % 2 == 0
                    and ptok in (("PUNCT", "("), ("PUNCT", ","))
                    and ntok == ("PUNCT", ",")
                )
                if in_let_bind:
                    if low.startswith("_xlpm."):
                        call_stack[-1]["locals"].add(low.removeprefix("_xlpm."))
                        out.append(text)
                    else:
                        call_stack[-1]["locals"].add(low)
                        out.append(f"_xlpm.{text}")
                    i += 1
                    continue
                all_locals: set[str] = set()
                for fr in call_stack:
                    if fr["locals"]:
                        all_locals |= fr["locals"]
                if low in all_locals and low not in ("true", "false") and not low.startswith("_xlpm."):
                    out.append(f"_xlpm.{text}")
                    i += 1
                    continue
            out.append(text)
            i += 1
            continue
        if kind == "PUNCT":
            if text in ("(", "{"):
                call_stack.append(
                    {"is_let": text == "(" and pending_func == "LET", "arg_idx": 0, "locals": set()}
                )
                pending_func = None
            elif text == ",":
                if call_stack:
                    call_stack[-1]["arg_idx"] += 1
            elif text in (")", "}"):
                if call_stack:
                    call_stack.pop()
            else:
                pending_func = None
            out.append(text)
            i += 1
            continue
        if kind != "WS":
            pending_func = None
        out.append(text)
        i += 1
    return "".join(out)
