from __future__ import annotations

import re

_FAST_SIMPLE_TAG_RE = re.compile(r"<[^<>]*>")


_FAST_QTAG_RE = re.compile(r"""<[A-Za-z/?!][^<>'"]*(?:(?:"[^"<]*"|'[^'<]*')[^<>'"]*)*>""")


_XML_MARKUP_RE = re.compile(
    r"""
    <(?:
        !--(?:[^-]++|-(?!->))*+-->
      | \?(?:[^?]++|\?(?!>))*+\?>
      | (?!!--|\?)[A-Za-z_:/!\x80-\U0010ffff](?:[^"'>]++|"[^"]*+"|'[^']*+')*+>
    )
    | (?P<open><[A-Za-z_:/!?\x80-\U0010ffff].*+)
    """,
    re.VERBOSE | re.DOTALL,
)


_HWS = r"\t\n\f\r\x20"


_HTML_ATTR = (
    rf"""[^{_HWS}/>][^{_HWS}/>=]*+"""
    rf"""(?:[{_HWS}]*+=[{_HWS}]*+(?:"[^"]*+"|'[^']*+'|[^{_HWS}>"'][^{_HWS}>]*+|(?=>))|(?![{_HWS}]*+=))"""
)


_HTML_TAG_BODY = rf"""/?[A-Za-z][^{_HWS}/>]*+(?:[{_HWS}/]++|{_HTML_ATTR})*+"""


_HTML_MARKUP_RE = re.compile(
    rf"""<(?:!--(?:-?>|(?:[^-]++|-(?!-!?>))*+--!?>)|(?!!--)[!?][^>]*+>|/(?![A-Za-z])[^>]*+>|{_HTML_TAG_BODY}>)"""
    r"""|(?P<open><[A-Za-z/!?].*+)""",
    re.DOTALL,
)


_HTML_OPEN_TAG_RE = re.compile(
    rf"""<(?P<name>/?[A-Za-z][^{_HWS}/>]*+)(?:[{_HWS}/]++|(?P<attr>{_HTML_ATTR}))*+(?P<rest>.*+)""", re.DOTALL
)


_HTML_ATTR_VALUE_RE = re.compile(rf"""[^{_HWS}/>][^{_HWS}/>=]*+[{_HWS}]*+=[{_HWS}]*+(["']?)""")


_XML_OPEN_QUOTE_RE = re.compile(r"""<(?:[^"'>]++|"[^"]*+"|'[^']*+')*+(["']?)""")


_CLOSED_COMMENT = r"<!--(?:-?>|(?:[^-]++|-(?!-!?>))*+--!?>)"


_STATELESS_MARKUP_RE = re.compile(_CLOSED_COMMENT + "|" + _FAST_QTAG_RE.pattern)


_AGREED_MARKUP_RE = re.compile(
    rf"""<(?:/?[A-Za-z][^{_HWS}/<>"'=]*+(?:[{_HWS}]++[^{_HWS}/<>"'=]++=(?:"[^"<]*+"|'[^'<]*+'))*+[{_HWS}]*+/?+>"""
    r"""|!--[^-<>"']*+(?:-[^-<>"']++)*+-->"""
    r"""|\?[^<>"'?]*+(?:(?:"[^"<>]*+"|'[^'<>]*+')[^<>"'?]*+)*+\?>)"""
)


_END_MARK = "\x00"


_MAX_OPEN_TOKEN_CARRY = 1_024


def _compress_open_xml(token: str) -> str:
    """Replace a long unclosed XML token with a short one that leaves the tokenizer in the same state."""
    if token.startswith("<!--"):
        return "<!--x" + token[-2:]
    if token.startswith("<?"):
        return "<?x" + token[-1:]
    m = _XML_OPEN_QUOTE_RE.match(token)
    return "<a " + (m.group(1) if m else "")


def _compress_open_html(token: str) -> str:
    """Replace a long unclosed HTML token with a short one that leaves the tokenizer in the same state."""
    if token.startswith("<!--"):
        return "<!--x" + token[-3:]
    m = _HTML_OPEN_TAG_RE.match(token)
    if m is None:
        return "<?x"
    if m.group("rest"):
        val = _HTML_ATTR_VALUE_RE.match(m.group("rest"))
        return "<a a=" + (val.group(1) if val else "")
    attr = m.group("attr")
    if attr is None:
        return "<a" if m.end("name") == len(token) else "<a "
    trailing = token[m.end("attr") :]
    val = _HTML_ATTR_VALUE_RE.match(attr)
    if val is None:
        return "<a a" if not trailing else ("<a " if "/" in trailing else "<a a ")
    return "<a a=x" if not trailing and not val.group(1) else "<a "


def _strip_markup(pattern: re.Pattern[str], carried: str, chunk: str) -> tuple[str, str]:
    """Remove every token `pattern` matches in ONE pass; return `(text, unclosed trailing token)`.

    `carried` is the unclosed token the previous chunk ended with."""
    text = carried + chunk
    if "<" not in text:
        return text, ""
    if carried and (first := pattern.match(text)) is not None and first.group("open") is not None:
        return "", text
    out = pattern.sub("", text + _END_MARK)
    if out.endswith(_END_MARK):
        return out[:-1], ""
    open_len = len(pattern.sub(r"\g<open>", text)) - len(out)
    return out, text[len(text) - open_len :]
