from __future__ import annotations

from sandbox_mcp.sandbox_helpers.formula_parts import _lex_formula_parts
from sandbox_mcp.sandbox_helpers.formula_rules import (
    _SPILL_CELL_REF_RE,
    _XLFN_PREFIX_FUNCS,
    _XLWS_PREFIX_FUNCS,
)

_NO_PART = ("", "")
_OPENING = ("PUNCT", "(")
_COMMA = ("PUNCT", ",")


class _OpenCall:
    """A bracket that is still open. In a LET call it also knows the names that were given to values."""

    def __init__(self, is_let: bool) -> None:
        self.is_let = is_let
        self.argument = 0
        self.let_names: set[str] = set()


def _stored_function_name(function: str) -> str:
    name = function.upper()
    if name in _XLWS_PREFIX_FUNCS:
        return f"_xlfn._xlws.{name}"
    return f"_xlfn.{name}" if name in _XLFN_PREFIX_FUNCS else function


def _is_let(part: tuple[str, str]) -> bool:
    kind, text = part
    return kind == "IDENT" and text.upper().removeprefix("_XLFN._XLWS.").removeprefix("_XLFN.") == "LET"


class _StoredFormula:
    """Rewrites the parts of a formula, one after the other, into the form that Excel keeps in the file."""

    def __init__(self, parts: list[tuple[str, str]]) -> None:
        self.parts = parts
        self.at = 0
        self.open_calls: list[_OpenCall] = []

    def text(self) -> str:
        out = ""
        while self.at < len(self.parts):
            out += self._spill_reference() or self._part()
            self.at += 1
        return out

    def _part_at(self, position: int) -> tuple[str, str]:
        return self.parts[position] if 0 <= position < len(self.parts) else _NO_PART

    def _neighbour(self, step: int) -> tuple[str, str]:
        """The nearest part before (`step` -1) or after (`step` 1) this one that is not white space."""
        position = self.at + step
        while self._part_at(position)[0] == "WS":
            position += step
        return self._part_at(position)

    def _spill_reference(self) -> str:
        """`B2#` or `Sheet!B2#` in the form of a function call; empty if there is none here."""
        sheet = self.parts[self.at][1] if self.parts[self.at][0] == "SHEET" else ""
        cell_at = self.at + bool(sheet)
        kind, cell = self._part_at(cell_at)
        is_cell = kind == "IDENT" and _SPILL_CELL_REF_RE.fullmatch(cell)
        if not is_cell or self._part_at(cell_at + 1)[0] != "HASH":
            return ""
        self.at = cell_at + 1
        return f"_xlfn.ANCHORARRAY({sheet}{cell})"

    def _part(self) -> str:
        kind, text = self.parts[self.at]
        if kind == "IDENT":
            return self._word(text)
        if kind == "PUNCT":
            self._follow_brackets(text)
        return text

    def _follow_brackets(self, sign: str) -> None:
        if sign in ("(", "{"):
            self.open_calls.append(_OpenCall(is_let=sign == "(" and _is_let(self._neighbour(-1))))
        elif self.open_calls and sign == ",":
            self.open_calls[-1].argument += 1
        elif self.open_calls and sign in (")", "}"):
            self.open_calls.pop()

    def _word(self, text: str) -> str:
        if self._neighbour(1) == _OPENING:
            return _stored_function_name(text)
        is_table = self._part_at(self.at + 1)[0] == "STRUCT"
        if is_table or self._neighbour(-1)[0] == "SHEET":
            return text
        name = text.lower()
        has_prefix = name.startswith("_xlpm.")
        if self._names_a_let_value():
            self.open_calls[-1].let_names.add(name.removeprefix("_xlpm."))
            return text if has_prefix else f"_xlpm.{text}"
        is_let_name = any(name in call.let_names for call in self.open_calls)
        if is_let_name and name not in ("true", "false") and not has_prefix:
            return f"_xlpm.{text}"
        return text

    def _names_a_let_value(self) -> bool:
        if not self.open_calls or not self.open_calls[-1].is_let or self.open_calls[-1].argument % 2:
            return False
        return self._neighbour(-1) in (_OPENING, _COMMA) and self._neighbour(1) == _COMMA


def _normalize_xlfn_formula(expr: str) -> str:
    """Normalize Excel 2013+/365 formulas into OOXML-compliant storage form:
    - Prefixes modern functions (`XLOOKUP`, `STDEV.S`, `FILTER`, `SORT`, etc.) with `_xlfn.` / `_xlfn._xlws.`
    - Converts spill-range refs (`B2#`, `'Sheet 1'!$B$2#`) into `_xlfn.ANCHORARRAY(...)`
    - Prefixes `LET(...)` local variables with `_xlpm.` on declarations and references (M-3, M-4)."""
    if not expr.startswith("="):
        return expr
    return "=" + _StoredFormula(_lex_formula_parts(expr[1:])).text()
