from __future__ import annotations

import re

_SAFE_WORD_FIELD_NAMES = frozenset(
    {
        "PAGE",
        "NUMPAGES",
        "SECTIONPAGES",
        "TOC",
        "REF",
        "PAGEREF",
        "NOTEREF",
        "SEQ",
        "STYLEREF",
        "TITLE",
        "AUTHOR",
        "SUBJECT",
        "DATE",
        "TIME",
        "CREATEDATE",
        "SAVEDATE",
        "PRINTDATE",
        "MERGEFIELD",
        "DOCPROPERTY",
        "HYPERLINK",
    }
)


_SAFE_EXTERNAL_HYPERLINK_PREFIXES = ("https://", "http://", "mailto:", "#")


_FIELD_TOKEN_RE = re.compile(r'"((?:\\.|[^"\\])*)"|(\S+)')


_HYPERLINK_NOARG_SWITCHES = frozenset({"\\h", "\\m", "\\n"})


_HYPERLINK_ONEARG_SWITCHES = frozenset({"\\l", "\\o", "\\t", "\\*"})


def _is_safe_external_hyperlink(target: str) -> bool:
    t = target.strip().lower()
    return not t or t.startswith(_SAFE_EXTERNAL_HYPERLINK_PREFIXES)


def _is_safe_word_field_instr(instr: str) -> bool:
    """Strict allow-list validation of Word field instructions (B2, 2b, 2d).

    Rejects quoted field names (`"DDEAUTO"`), `DDE`, `DDEAUTO`, `QUOTE`, `INCLUDEPICTURE`, `INCLUDETEXT`,
    `LINK`, `IMPORT`, `MACROBUTTON`, etc., while permitting benign document fields (`PAGE`, `NUMPAGES`,
    `TOC`, `REF`, `PAGEREF`, `DATE`, etc.) and `HYPERLINK` with either an internal bookmark (`\\l`) or an
    allow-listed `http://`/`https://`/`mailto:`/`#` URI.
    """
    raw = instr.strip()
    if not raw:
        return True
    if raw[0] in ('"', "'"):
        return False
    tokens: list[tuple[str, bool]] = []
    for m in _FIELD_TOKEN_RE.finditer(raw):
        if m.group(1) is not None:
            tokens.append((m.group(1), True))
        else:
            unquoted = m.group(2)
            if '"' in unquoted or "'" in unquoted:
                return False
            tokens.append((unquoted, False))
    if not tokens:
        return True
    fname = tokens[0][0].upper()
    if fname not in _SAFE_WORD_FIELD_NAMES:
        return False
    if fname == "HYPERLINK":
        has_local_switch = False
        url_args: list[str] = []
        i = 1
        while i < len(tokens):
            tok, quoted = tokens[i]
            low_t = tok.lower()
            if not quoted and low_t in _HYPERLINK_ONEARG_SWITCHES:
                if i + 1 >= len(tokens):
                    return False
                arg_tok, arg_quoted = tokens[i + 1]
                if not arg_quoted and arg_tok.startswith("\\"):
                    return False
                if low_t == "\\l":
                    has_local_switch = True
                i += 2
                continue
            if not quoted and low_t in _HYPERLINK_NOARG_SWITCHES:
                i += 1
                continue
            url_args.append(tok)
            i += 1
        if not url_args:
            return has_local_switch
        return all(bool(u.strip()) and _is_safe_external_hyperlink(u) for u in url_args)
    return True


def _is_dangerous_word_field(instr: str) -> bool:
    return not _is_safe_word_field_instr(instr)
