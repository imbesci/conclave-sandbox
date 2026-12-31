from __future__ import annotations

from collections.abc import Container
from dataclasses import dataclass, field

from sandbox_mcp.office.formulas.function_names import (
    _SAFE_EXCEL_FUNCTION_NAMES,
    _XLFN_SAFE_FUNCTIONS,
    _XLWS_SAFE_FUNCTIONS,
)

_SHEET_TARGETS = ("REF", "COL", "ROW", "NUMBER", "ERROR")
_RANGE_STARTS = ("REF", "COL", "ROW", "NUMBER", "RPAREN")
_ARRAY_CONSTANTS = ("NUMBER", "STRING", "BOOL", "ERROR")


@dataclass
class OpenBracket:
    """A bracket that is still open: a function call, plain parentheses or an array constant."""

    kind: str
    function: str = ""
    argument: int = 0
    let_names: set[str] = field(default_factory=set)


def _allowed_function(name: str) -> str | None:
    """The plain name of a function that is allowed, without its `_XLFN.` prefix."""
    if name.startswith("_XLFN._XLWS."):
        plain = name.removeprefix("_XLFN._XLWS.")
        return plain if plain in _XLWS_SAFE_FUNCTIONS else None
    if name.startswith("_XLFN."):
        plain = name.removeprefix("_XLFN.")
        return plain if plain in _XLFN_SAFE_FUNCTIONS else None
    return name if name in _SAFE_EXCEL_FUNCTION_NAMES else None


class FormulaGrammar:
    """Walks the tokens of a formula and stops at the first one that is out of place or not allowed.

    Each `_read_…` method handles one kind of token and returns what is wrong with it, or None.
    """

    def __init__(
        self, tokens: list[tuple[str, str]], allowed_names: Container[str], allow_multi_area: bool
    ) -> None:
        self.tokens = tokens
        self.allowed_names = allowed_names
        self.allow_multi_area = allow_multi_area
        self.open: list[OpenBracket] = []
        self.expect_operand = True
        self.at = 0

    def first_problem(self) -> str | None:
        while self.at < len(self.tokens):
            kind, value = self.tokens[self.at]
            in_array = bool(self.open) and self.open[-1].kind == "ARRAY"
            problem = self._read_in_array(kind, value) if in_array else self._read(kind, value)
            if problem is not None:
                return problem
            self.at += 1
        if self.open:
            return "unclosed parenthesis or brace"
        if self.expect_operand:
            return "incomplete expression"
        return None

    def _read(self, kind: str, value: str) -> str | None:
        match kind:
            case "FUNC":
                return self._read_function(value)
            case "LBRACE" | "LPAREN":
                return self._read_opening(kind, value)
            case "RPAREN":
                return self._read_closing()
            case "PERCENT":
                return "unexpected '%'" if self.expect_operand else None
            case "SHEET":
                return self._read_sheet(value)
            case "COL" | "ROW":
                return self._read_column_or_row(kind, value)
            case "IDENT":
                return self._read_name(value)
            case "REF" | "NUMBER" | "STRING" | "BOOL" | "ERROR":
                return self._read_operand(value)
            case "COLON":
                return self._read_colon()
            case "COMMA":
                return self._read_comma()
            case "OP":
                return self._read_operator(value)
            case "RBRACE" | "SEMI":
                return f"unexpected {value!r}"
        return f"unexpected token {value!r}"

    def _kind_at(self, position: int) -> str:
        return self.tokens[position][0] if 0 <= position < len(self.tokens) else ""

    def _read_in_array(self, kind: str, value: str) -> str | None:
        if kind == "RBRACE":
            if self.expect_operand:
                return "empty array constant element"
            self.open.pop()
            return None
        if kind in ("COMMA", "SEMI"):
            if self.expect_operand:
                return "missing array constant element"
            self.expect_operand = True
            return None
        if self.expect_operand and kind == "OP" and value in ("+", "-"):
            return None
        if self.expect_operand and kind in _ARRAY_CONSTANTS:
            self.expect_operand = False
            return None
        return f"disallowed token {value!r} in array constant"

    def _read_function(self, value: str) -> str | None:
        if not self.expect_operand:
            return f"unexpected function call {value}"
        function = _allowed_function(value)
        if function is None:
            return f"disallowed function {value!r}"
        if self._kind_at(self.at + 1) != "LPAREN":
            return f"missing '(' after {value!r}"
        self.open.append(OpenBracket("FUNC", function))
        self.at += 1
        return None

    def _read_opening(self, kind: str, value: str) -> str | None:
        if not self.expect_operand:
            return f"unexpected '{value}'"
        self.open.append(OpenBracket("ARRAY" if kind == "LBRACE" else "PAREN"))
        return None

    def _read_closing(self) -> str | None:
        if not self.open:
            return "unmatched ')'"
        if self.expect_operand:
            if self.open[-1].kind != "FUNC":
                return "empty parentheses"
            if self._kind_at(self.at - 1) not in ("LPAREN", "COMMA"):
                return "missing operand before ')'"
        self.open.pop()
        self.expect_operand = False
        return None

    def _read_sheet(self, value: str) -> str | None:
        if not self.expect_operand:
            return f"unexpected sheet prefix {value!r}"
        if self._kind_at(self.at + 1) not in _SHEET_TARGETS:
            return f"invalid target after sheet prefix {value!r}"
        return None

    def _read_column_or_row(self, kind: str, value: str) -> str | None:
        in_range = "COLON" in (self._kind_at(self.at - 1), self._kind_at(self.at + 1))
        if self.expect_operand and (in_range or (kind == "COL" and self._column_is_a_name(value))):
            self.expect_operand = False
            return None
        return f"unexpected {kind.lower()} reference {value!r}"

    def _column_is_a_name(self, value: str) -> bool:
        if value.startswith("$"):
            return False
        if self._names_a_let_value():
            self._remember_let_name(value.lower())
            return True
        return self._is_known(value.lower())

    def _read_name(self, value: str) -> str | None:
        if not self.expect_operand:
            return f"unexpected identifier {value!r}"
        name = value.lower()
        if self._names_a_let_value():
            bare = name.removeprefix("_xlpm.")
            if bare != name and (not bare or "." in bare):
                return f"invalid LET parameter {value!r}"
            self._remember_let_name(bare)
        elif not self._is_known(name):
            return f"unknown identifier {value!r}"
        self.expect_operand = False
        return None

    def _names_a_let_value(self) -> bool:
        """Whether this token is a name that a LET call is giving to a value."""
        if not self.open or self._kind_at(self.at + 1) != "COMMA":
            return False
        inside = self.open[-1]
        return inside.kind == "FUNC" and inside.function == "LET" and inside.argument % 2 == 0

    def _remember_let_name(self, bare: str) -> None:
        self.open[-1].let_names |= {bare, f"_xlpm.{bare}"}

    def _is_known(self, name: str) -> bool:
        return name in self.allowed_names or any(name in bracket.let_names for bracket in self.open)

    def _read_operand(self, value: str) -> str | None:
        if not self.expect_operand:
            return f"unexpected operand {value!r}"
        self.expect_operand = False
        return None

    def _read_colon(self) -> str | None:
        if self.expect_operand or self._kind_at(self.at - 1) not in _RANGE_STARTS:
            return "invalid range operator ':'"
        self.expect_operand = True
        return None

    def _read_comma(self) -> str | None:
        if not self.open and not self.allow_multi_area:
            return "unexpected ',' outside function call"
        if self.open and self.open[-1].kind == "FUNC":
            self.open[-1].argument += 1
        elif self.expect_operand:
            return "missing operand before ','"
        self.expect_operand = True
        return None

    def _read_operator(self, value: str) -> str | None:
        if self.expect_operand:
            return None if value in ("+", "-") else f"unexpected operator {value!r}"
        self.expect_operand = True
        return None
