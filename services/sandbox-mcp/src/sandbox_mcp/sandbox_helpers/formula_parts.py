from __future__ import annotations

from sandbox_mcp.sandbox_helpers.formula_rules import _ERROR_LITERAL_RE, _XLFN_IDENT_RE


def _end_of_spaces(text: str, start: int) -> int:
    end = start
    while end < len(text) and text[end].isspace():
        end += 1
    return end


def _end_of_quotes(text: str, start: int) -> int:
    """Just past the quote that closes the one at `start`; past the end of the text if none does."""
    quote = text[start]
    at = start + 1
    while at < len(text):
        if text[at] != quote:
            at += 1
        elif text[at + 1 : at + 2] == quote:
            at += 2
        else:
            break
    return at + 1


def _end_of_table_reference(text: str, start: int) -> int:
    at = start + 1
    depth = 1
    while at < len(text) and depth > 0:
        if text[at] == "'" and text[at + 1 : at + 2] in ("'", "[", "]", "#", "@"):
            at += 2
            continue
        if text[at] == "[":
            depth += 1
        elif text[at] == "]":
            depth -= 1
        at += 1
    return at


def _next_part(body: str, at: int) -> tuple[str, int]:
    """The kind of the part that starts at `at`, and where that part ends."""
    char = body[at]
    if char.isspace():
        return "WS", _end_of_spaces(body, at)
    if char == '"':
        return "STRING", _end_of_quotes(body, at)
    if char == "'":
        end = _end_of_quotes(body, at)
        return ("SHEET", end + 1) if body[end : end + 1] == "!" else ("QUOTED", end)
    if char == "[":
        return "STRUCT", _end_of_table_reference(body, at)
    if char == "#":
        error = _ERROR_LITERAL_RE.match(body[at:])
        return ("ERROR", at + error.end()) if error else ("HASH", at + 1)
    word = _XLFN_IDENT_RE.match(body, at)
    if word:
        end = word.end()
        return ("SHEET", end + 1) if body[end : end + 1] == "!" else ("IDENT", end)
    return "PUNCT", at + 1


def _lex_formula_parts(body: str) -> list[tuple[str, str]]:
    """Tokenize an Excel formula body preserving exact whitespace/punctuation for safe AST-free rewrites."""
    parts: list[tuple[str, str]] = []
    at = 0
    while at < len(body):
        kind, end = _next_part(body, at)
        parts.append((kind, body[at:end]))
        at = end
    return parts
