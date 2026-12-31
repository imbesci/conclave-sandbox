from __future__ import annotations

import re

_SS_STREAM_TEXT_LOCALS = frozenset(
    {
        "definedName",
        "f",
        "calculatedColumnFormula",
        "totalsRowFormula",
        "formula",
        "formula1",
        "formula2",
    }
)


_WML_STREAM_TEXT_LOCALS = frozenset({"instrText", "delInstrText"})


_MAX_METADATA_PART_BYTES = 2_000_000


_MAX_AUDIT_RELS = 10_000


_MAX_DEFINED_NAMES = 5_000


_MAX_PIVOT_ITEM_NAMES = 50_000


_MAX_PIVOT_NAME_LEN = 255


_MAX_DEFERRED_FORMULAS = 2_000


_MAX_TEXT_EL_CHILDREN = 32


_MAX_FORMULA_TEXT_LEN = 16_384


_MAX_WORD_FIELD_NESTING = 64


_MAX_WORD_FIELD_CHUNKS = 512


_INTEGRAL_DECIMAL_RE = re.compile(r"-?[0-9]+\.0+")


_ODS_ENDPOINT_RE = re.compile(
    r"^(?:\$?('(?:''|[^'])+'|[^\s.\[\]:;,'\"#/\\]+))?\.(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)$"
)


_ODS_BRACKET_RE = re.compile(r"\[([^\[\]]{1,200})\]")


_ODS_ERR_BRACKET_RE = re.compile(
    r"\[(#(?:REF!|N/A|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!))\]", re.IGNORECASE
)


_ODS_FUNC_PFX_RE = re.compile(
    r"(?<![A-Za-z0-9_.])(?:COM\.MICROSOFT|LEGACY|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\.(?=[A-Za-z_][A-Za-z0-9_.]*\s*\()",
    re.IGNORECASE,
)


_ODS_SIMPLE_SHEET_RE = re.compile(r"^[A-Za-z0-9_]+$")


_ODF_DANGEROUS_ELEMENTS = frozenset(
    {
        "event-listener",
        "dde-link",
        "dde-connection",
        "dde-connection-decl",
        "dde-source",
        "table-source",
        "cell-range-source",
        "database-source-sql",
        "database-source-table",
        "database-source-query",
        "object-ole",
        "applet",
        "plugin",
    }
)


_ODF_SAFE_COND_FUNCS = frozenset(
    {
        "cell-content",
        "cell-content-is-between",
        "cell-content-is-not-between",
        "cell-content-is-in-list",
        "cell-content-is-not-in-list",
        "cell-content-is-whole-number",
        "cell-content-is-decimal-number",
        "cell-content-is-date",
        "cell-content-is-time",
        "cell-content-text-length",
        "cell-content-text-length-is-between",
        "cell-content-text-length-is-not-between",
        "cell-content-text-length-is-equal",
        "cell-content-text-length-is-not-equal",
        "cell-content-text-length-is-less-than",
        "cell-content-text-length-is-greater-than",
        "cell-content-text-length-is-less-than-or-equal",
        "cell-content-text-length-is-greater-than-or-equal",
        "is-true-formula",
        "formula-is",
        "between",
        "not-between",
        "begins-with",
        "ends-with",
        "contains-text",
        "not-contains-text",
        "contains-error",
        "no-error",
        "is-error",
        "is-no-error",
        "top-elements",
        "bottom-elements",
        "top-percent",
        "bottom-percent",
        "above-average",
        "below-average",
        "above-equal-average",
        "below-equal-average",
        "duplicate",
        "unique",
        "is-duplicate",
        "is-unique",
        "is-date",
        "true",
        "false",
    }
)
