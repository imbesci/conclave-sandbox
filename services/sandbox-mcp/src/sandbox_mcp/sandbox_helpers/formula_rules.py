from __future__ import annotations

import re

_UNSAFE_FORMULA_FUNCS = frozenset(
    {
        "WEBSERVICE",
        "HYPERLINK",
        "IMPORTXML",
        "IMPORTHTML",
        "IMPORTDATA",
        "IMPORTFEED",
        "IMPORTRANGE",
        "ENCODEURL",
        "FILTERXML",
        "IMAGE",
        "RTD",
        "DDE",
        "CALL",
        "REGISTER",
        "REGISTER.ID",
        "EUROCONVERT",
        "SQL.REQUEST",
        "CUBEVALUE",
        "CUBEMEMBER",
        "CUBESET",
        "CUBERANKEDMEMBER",
        "CUBEMEMBERPROPERTY",
        "CUBEKPIMEMBER",
        "CUBESETCOUNT",
        "STOCKHISTORY",
        "FIELDVALUE",
        "EXEC",
        "CMD",
        "SYSTEM",
        "EVALUATE",
        "PY",
        "INDIRECT",
        "OFFSET",
        "INFO",
        "CELL",
        "FILES",
        "FOPEN",
        "FREAD",
        "FWRITE",
        "GET.WORKBOOK",
        "GET.CELL",
        "GET.DOCUMENT",
        "GET.NAME",
        "SET.NAME",
        "RUN",
    }
)


_UNSAFE_QUOTED_SHEET_RE = re.compile(
    r"\[[^\]]*\]|https?://|ftp://|file:|\\\\|//|^[A-Za-z]:[\\/]", re.IGNORECASE
)


_UNSAFE_FUNC_CALL_RE = re.compile(r"(?<![A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)\s*\(")


_UNSAFE_STRUCT_EXT_RE = re.compile(r"https?://|ftp://|file:|\\\\|//|\||[A-Za-z]:[\\/]", re.IGNORECASE)


_AFTER_BRACKET_BANG_RE = re.compile(r"^\s*[^+\-*/&,)=<>^;{}\s\[\]]+!")


_ILLEGAL_XL_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


_ROW_TMPL_RE = re.compile(r"\{(?:r|row)([+-]\d+)?\}")


_CELL_COL_TMPL_RE = re.compile(r"(?<![A-Za-z0-9_!'])\$?([A-Za-z]{1,3})\$?\{(?:r|row)\}")


_RATIO_FORMATS = frozenset({"%", "%0", "%2", "%pts", "%pts0", "x", "x2", "bps"})


_XLWS_PREFIX_FUNCS = frozenset({"FILTER", "SORT"})


_XLFN_PREFIX_FUNCS = frozenset(
    {
        "IFS",
        "IFNA",
        "XLOOKUP",
        "XMATCH",
        "MAXIFS",
        "MINIFS",
        "SWITCH",
        "TEXTJOIN",
        "CONCAT",
        "TEXTBEFORE",
        "TEXTAFTER",
        "TEXTSPLIT",
        "SORTBY",
        "UNIQUE",
        "LET",
        "SEQUENCE",
        "TAKE",
        "DROP",
        "HSTACK",
        "VSTACK",
        "CHOOSECOLS",
        "CHOOSEROWS",
        "TOCOL",
        "TOROW",
        "STDEV.S",
        "STDEV.P",
        "VAR.S",
        "VAR.P",
        "PERCENTILE.INC",
        "PERCENTILE.EXC",
        "QUARTILE.INC",
        "QUARTILE.EXC",
        "PERCENTRANK.INC",
        "PERCENTRANK.EXC",
        "RANK.EQ",
        "RANK.AVG",
        "MODE.SNGL",
        "COVARIANCE.P",
        "COVARIANCE.S",
        "CONFIDENCE.NORM",
        "CONFIDENCE.T",
        "ERF.PRECISE",
        "ERFC.PRECISE",
        "FORECAST.LINEAR",
        "NORM.S.DIST",
        "NORM.S.INV",
        "NORM.DIST",
        "NORM.INV",
        "T.DIST",
        "T.DIST.2T",
        "T.INV",
        "T.INV.2T",
        "LOGNORM.DIST",
        "LOGNORM.INV",
        "EXPON.DIST",
        "POISSON.DIST",
        "BINOM.DIST",
        "CHISQ.DIST",
        "F.DIST",
        "CEILING.MATH",
        "FLOOR.MATH",
        "DAYS",
        "ISOWEEKNUM",
        "PDURATION",
        "RRI",
        "XOR",
        "NUMBERVALUE",
        "UNICHAR",
        "UNICODE",
    }
)


_DYNAMIC_ARRAY_FUNCS = frozenset(
    {
        "FILTER",
        "SORT",
        "SORTBY",
        "UNIQUE",
        "SEQUENCE",
        "TAKE",
        "DROP",
        "HSTACK",
        "VSTACK",
        "CHOOSECOLS",
        "CHOOSEROWS",
        "TOCOL",
        "TOROW",
        "TEXTSPLIT",
        "ANCHORARRAY",
    }
)


_XLFN_IDENT_RE = re.compile(r"(?:[^\W\d]|[_$])(?:\w|[.$])*")


_SPILL_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}$")


_ERROR_LITERAL_RE = re.compile(r"^#(?:N/A|REF!|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|CALC!|SPILL!)", re.IGNORECASE)
