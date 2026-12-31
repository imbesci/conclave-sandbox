from __future__ import annotations

import re

from sandbox_mcp.office.formulas.quoted import quote_end
from sandbox_mcp.office.formulas.table_references import _scan_struct_ref
from sandbox_mcp.office.xml_names import _INVALID_SHEET_CHARS_RE

_CELL_REF_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})")
_COL_ONLY_RE = re.compile(r"^\$?[A-Z]{1,3}$", re.IGNORECASE)
_ROW_ONLY_RE = re.compile(r"^\$[1-9][0-9]{0,6}$")
_NUM_RE = re.compile(r"^(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
_ERROR_LIT_RE = re.compile(r"^#(?:N/A|REF!|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!)", re.IGNORECASE)
_UNQUOTED_IDENT_RE = re.compile(r"^(?:[^\W\d]|[_$])(?:\w|[.$])*")
_TWO_SIGN_OPERATORS = ("<>", "<=", ">=")
_SIGN_KINDS = {
    "(": "LPAREN",
    ")": "RPAREN",
    ",": "COMMA",
    ":": "COLON",
    "{": "LBRACE",
    "}": "RBRACE",
    ";": "SEMI",
    "%": "PERCENT",
    **dict.fromkeys("+-*/^&=<>", "OP"),
}


def _col_to_index(col_s: str) -> int:
    n = 0
    for ch in col_s.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _is_valid_cell_ref(tok: str) -> bool:
    match = _CELL_REF_RE.fullmatch(tok)
    if not match:
        return False
    return 1 <= _col_to_index(match.group(1)) <= 16_384 and 1 <= int(match.group(2)) <= 1_048_576


def _word_token(word: str) -> tuple[str, str]:
    """The token for a word that is not a sheet, a table or a function."""
    upper = word.upper()
    if upper in ("TRUE", "FALSE"):
        return ("BOOL", upper)
    if _is_valid_cell_ref(word):
        return ("REF", upper)
    if _ROW_ONLY_RE.fullmatch(word):
        return ("ROW", word)
    if _COL_ONLY_RE.fullmatch(word):
        return ("COL", upper)
    return ("IDENT", word)


def _sheet_names_are_safe(names: str) -> bool:
    if not names or "//" in names or "\\" in names:
        return False
    parts = names.split(":") if names.count(":") == 1 else [names]
    return all(part and not _INVALID_SHEET_CHARS_RE.search(part) for part in parts)


class FormulaLexer:
    """Reads a formula from left to right; each `_read_…` method adds a token, or returns False if it is not allowed."""

    def __init__(self, body: str, allow_pivot_quoted_names: bool) -> None:
        self.body = body
        self.allow_pivot_quoted_names = allow_pivot_quoted_names
        self.tokens: list[tuple[str, str]] = []
        self.at = 0

    def read_all(self) -> list[tuple[str, str]] | None:
        while self.at < len(self.body):
            if self.body[self.at].isspace():
                self.at += 1
            elif not self._read_token():
                return None
        return self.tokens

    def _read_token(self) -> bool:
        char = self.body[self.at]
        if char == "[":
            return self._read_table_reference()
        if char == '"':
            end = quote_end(self.body, self.at)
            return end is not None and self._add("STRING", end)
        if char == "'":
            return self._read_quoted_name()
        if self.body[self.at : self.at + 2] in _TWO_SIGN_OPERATORS:
            return self._add("OP", self.at + 2)
        if char in _SIGN_KINDS:
            return self._add(_SIGN_KINDS[char], self.at + 1)
        if char == "#":
            return self._read_error_or_spill()
        if char.isdigit() or (char == "." and self.body[self.at + 1 : self.at + 2].isdigit()):
            number = _NUM_RE.match(self.body[self.at :])
            return number is not None and self._add("NUMBER", self.at + number.end())
        return self._read_word()

    def _add(self, kind: str, end: int, text: str | None = None) -> bool:
        """Take everything up to `end` as one token. `text` is given if it differs from what the formula says."""
        self.tokens.append((kind, self.body[self.at : end] if text is None else text))
        self.at = end
        return True

    def _read_table_reference(self) -> bool:
        if self.body[self.at : self.at + 2] not in ("[@", "[#", "[["):
            return False
        end = _scan_struct_ref(self.body, self.at)
        return end is not None and self._add("REF", end)

    def _read_quoted_name(self) -> bool:
        end = quote_end(self.body, self.at)
        if end is None:
            return False
        name = self.body[self.at + 1 : end - 1].replace("''", "'")
        if self.body[end : end + 1] == "!":
            return _sheet_names_are_safe(name) and self._add("SHEET", end + 1)
        if not self.allow_pivot_quoted_names or not name or "://" in name or "\\" in name:
            return False
        return self._add("IDENT", end, name)

    def _read_error_or_spill(self) -> bool:
        error = _ERROR_LIT_RE.match(self.body[self.at :])
        if error:
            return self._add("ERROR", self.at + error.end(), error.group(0).upper())
        kind, text = self.tokens[-1] if self.tokens else ("", "")
        if kind != "REF" or text.endswith("#"):
            return False
        self.tokens[-1] = ("REF", text + "#")
        self.at += 1
        return True

    def _read_word(self) -> bool:
        match = _UNQUOTED_IDENT_RE.match(self.body[self.at :])
        if not match:
            return False
        word = match.group(0)
        end = self.at + len(word)
        next_char = self.body[end : end + 1]
        if next_char == "!":
            return not _INVALID_SHEET_CHARS_RE.search(word) and self._add("SHEET", end + 1)
        if next_char == "[":
            table_end = _scan_struct_ref(self.body, end, allow_empty=True)
            return table_end is not None and self._add("REF", table_end)
        if self.body[end:].lstrip().startswith("("):
            return self._add("FUNC", end, word.upper())
        kind, text = _word_token(word)
        return self._add(kind, end, text)


def _tokenize_excel_formula(
    body: str,
    *,
    allow_pivot_quoted_names: bool = False,
) -> list[tuple[str, str]] | None:
    """Lex an Excel formula body (without leading `=`) into typed tokens. Returns None on illegal syntax."""
    return FormulaLexer(body, allow_pivot_quoted_names).read_all()
