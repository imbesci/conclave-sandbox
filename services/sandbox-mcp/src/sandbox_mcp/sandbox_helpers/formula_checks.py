from __future__ import annotations

from sandbox_mcp.sandbox_helpers.formula_rules import (
    _AFTER_BRACKET_BANG_RE,
    _UNSAFE_FORMULA_FUNCS,
    _UNSAFE_FUNC_CALL_RE,
    _UNSAFE_QUOTED_SHEET_RE,
    _UNSAFE_STRUCT_EXT_RE,
)


def _scan_formula_tokens(expr: str, out: list[str], i, n):
    while i < n:
        ch = expr[i]
        if ch == '"':
            i += 1
            closed = False
            while i < n:
                if expr[i] == '"':
                    if i + 1 < n and expr[i + 1] == '"':
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                i += 1
            if not closed:
                return True
            out.append('""')
        elif ch == "'":
            i += 1
            closed = False
            buf: list[str] = []
            while i < n:
                if expr[i] == "'":
                    if i + 1 < n and expr[i + 1] == "'":
                        buf.append("'")
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                buf.append(expr[i])
                i += 1
            if not closed:
                return True
            sheet_content = "".join(buf)
            if _UNSAFE_QUOTED_SHEET_RE.search(sheet_content):
                return True
            out.append("'S'")
        elif ch == "[":
            prev_ch = expr[i - 1] if i > 0 else ""
            has_table_prefix = bool(prev_ch and (prev_ch.isalnum() or prev_ch in ("_", ".")))
            if not has_table_prefix and expr[i : i + 2] not in ("[@", "[#", "[["):
                return True
            j = i + 1
            depth = 1
            sbuf: list[str] = []
            while j < n and depth > 0:
                c = expr[j]
                if c == "'" and j + 1 < n and expr[j + 1] in ("'", "[", "]", "#", "@"):
                    sbuf.append(expr[j + 1])
                    j += 2
                    continue
                if c == "[":
                    depth += 1
                    if depth > 2:
                        return True
                    sbuf.append(c)
                    j += 1
                    continue
                if c == "]":
                    depth -= 1
                    if depth > 0:
                        sbuf.append(c)
                    j += 1
                    continue
                if c in ("\n", "\r", "|"):
                    return True
                sbuf.append(c)
                j += 1
            if depth != 0:
                return True
            inner = "".join(sbuf)
            if (
                (not inner and not has_table_prefix)
                or _UNSAFE_STRUCT_EXT_RE.search(inner)
                or _AFTER_BRACKET_BANG_RE.match(expr[j:])
            ):
                return True
            out.append("[COL]")
            i = j
        elif ch in ("]", "|"):
            return True
        else:
            out.append(ch)
            i += 1


def _formula_is_unsafe(expr: str) -> bool:
    """Lexical scanner rejecting network/DDE/external-workbook/command/dynamic-eval formulas while properly
    handling quoted strings, quoted sheet names, `_xlfn.`/`_xll.` prefixes, and structured table refs."""
    out: list[str] = []
    i = 0
    n = len(expr)
    decided = _scan_formula_tokens(expr, out, i, n)
    if decided is not None:
        return decided
    stripped = "".join(out)
    if "##" in stripped:
        return True
    for m in _UNSAFE_FUNC_CALL_RE.finditer(stripped):
        fn = m.group(1).upper()
        if fn.startswith("_XLL."):
            return True
        fn = fn.removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.")
        if fn in _UNSAFE_FORMULA_FUNCS:
            return True
    return False
