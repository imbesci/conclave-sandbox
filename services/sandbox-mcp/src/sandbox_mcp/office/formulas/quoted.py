from __future__ import annotations


def quote_end(text: str, start: int) -> int | None:
    """Where the quoted text that opens at `start` ends (just past its closing quote), or None if it never closes.

    A doubled quote inside it is an escaped quote.
    """
    quote = text[start]
    at = start + 1
    while at < len(text):
        if text[at] != quote:
            at += 1
        elif text[at + 1 : at + 2] == quote:
            at += 2
        else:
            return at + 1
    return None
