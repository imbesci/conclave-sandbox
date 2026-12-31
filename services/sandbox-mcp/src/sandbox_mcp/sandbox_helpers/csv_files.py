from __future__ import annotations

import csv
import glob
import io
import itertools
import json
import os
import re
from typing import Any

from sandbox_mcp.sandbox_helpers.cells import _dedupe_columns

CSV_SAMPLE_CHARS = 65_536


_DOT_DECIMAL_RE = re.compile(r"[-+]?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|\d{1,3}(?:,\d{3})+\.\d+)")


_COMMA_DECIMAL_RE = re.compile(r"[-+]?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|\d{1,3}(?:\.\d{3})+,\d+)")


def csv_separator(sample: str) -> str:
    """What stands between a CSV's fields: ";" when only that cuts its first rows evenly, as Excel saves them where the
    decimal mark is a comma, and "," otherwise. The edge's upload reader decides the same way."""

    def even(separator: str) -> bool:
        reader = csv.reader(io.StringIO(sample, newline=""), delimiter=separator)
        try:
            rows = list(itertools.islice((r for r in reader if any(c.strip() for c in r)), 21))
        except csv.Error:
            return False
        if len(rows) < 21 and len(sample) >= CSV_SAMPLE_CHARS:
            rows = rows[:-1]
        rows = rows[:20]
        return len(rows) > 1 and len(rows[0]) > 1 and all(len(r) == len(rows[0]) for r in rows)

    return ";" if even(";") and not even(",") and not even("\t") else ","


def _csv_options(path: str, kwargs: dict[str, Any]) -> None:
    """Tell pandas about a CSV saved with semicolons, unless the caller already said how to read it."""
    if {"sep", "delimiter", "dialect"} & kwargs.keys() or not os.path.isfile(path):
        return
    encoding = kwargs.get("encoding") or "utf-8-sig"
    with open(path, encoding=encoding, errors="replace", newline="") as fh:
        sample = fh.read(CSV_SAMPLE_CHARS)
    if csv_separator(sample) != ";":
        return
    kwargs["sep"] = ";"
    cells = [c.strip().strip('"') for c in re.split(r"[;\r\n]", sample)]
    dots = any(map(_DOT_DECIMAL_RE.fullmatch, cells)) and not any(map(_COMMA_DECIMAL_RE.fullmatch, cells))
    if not dots and kwargs.get("thousands") != ",":
        kwargs.setdefault("decimal", ",")


def load_table(path: str, sheet: int | str | None = 0, **kwargs: Any) -> Any:
    """Load CSV, TSV, Excel (.xlsx/.xlsm), Parquet, or JSON into a pandas DataFrame with stripped, unique column names."""
    import pandas as pd

    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        _csv_options(path, kwargs)
        df = pd.read_csv(path, **kwargs)
    elif ext == ".tsv":
        kwargs.setdefault("sep", "\t")
        df = pd.read_csv(path, **kwargs)
    elif ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
        if "sheet_name" not in kwargs:
            kwargs["sheet_name"] = 0 if sheet is None else sheet
        df = pd.read_excel(path, **kwargs)
        if isinstance(df, dict):
            df = next(iter(df.values()), pd.DataFrame())
    elif ext == ".parquet":
        df = pd.read_parquet(path, **kwargs)
    elif ext == ".json":
        with open(path, encoding="utf-8") as fh:
            raw = json.load(fh)
        if isinstance(raw, list):
            df = pd.DataFrame(raw)
        elif isinstance(raw, dict):
            list_val = next(
                (v for v in raw.values() if isinstance(v, list) and v and isinstance(v[0], dict)), None
            )
            df = pd.DataFrame(list_val if list_val is not None else [raw])
        else:
            df = pd.DataFrame({"value": [raw]})
    else:
        raise ValueError(f"Unsupported table format: {path}")
    df.columns = _dedupe_columns(list(df.columns))
    return df


def inspect_files(paths: str | list[str] | None = None, *, max_rows: int = 2) -> dict[str, Any]:
    """Inspect all tabular/document files in ``data/`` (or ``paths``) in one concise printout to avoid exploratory loops."""
    if paths is None:
        found = sorted(
            p
            for p in glob.glob("data/**/*", recursive=True)
            if os.path.isfile(p) and not os.path.basename(p).startswith(".")
        )
    elif isinstance(paths, str):
        found = [paths]
    else:
        found = list(paths)

    summary: dict[str, Any] = {}
    if not found:
        print("No files found in data/.")
        return summary

    for p in found:
        ext = os.path.splitext(p)[1].lower()
        size_kb = round(os.path.getsize(p) / 1024.0, 1) if os.path.exists(p) else 0.0
        info: dict[str, Any] = {"size_kb": size_kb, "ext": ext}
        try:
            if ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
                import pandas as pd

                xl = pd.ExcelFile(p)
                sheets_info: dict[str, Any] = {}
                print(f"=== {p} ({size_kb} KB, {len(xl.sheet_names)} sheets) ===")
                for sname in xl.sheet_names[:20]:
                    df = xl.parse(sname, nrows=max(max_rows + 8, 12))
                    df.columns = _dedupe_columns(list(df.columns))
                    cols = [f"{c}:{df.dtypes.iloc[i]}" for i, c in enumerate(df.columns[:25])]
                    sheets_info[sname] = {"cols": list(df.columns), "preview_rows": len(df)}
                    print(f"  [{sname}] cols({len(df.columns)}): {', '.join(cols)}")
                    if max_rows > 0 and len(df) > 0:
                        shown = 0
                        for row in df.to_dict(orient="records"):
                            compact = {str(k).strip(): v for k, v in list(row.items())[:8] if str(v) != "nan"}
                            if not compact:
                                continue
                            print(f"    sample: {compact}")
                            shown += 1
                            if shown >= max(max_rows, 3):
                                break
                info["sheets"] = sheets_info
            elif ext in (".csv", ".tsv", ".parquet"):
                df = load_table(p)
                cols = [f"{c}:{df.dtypes.iloc[i]}" for i, c in enumerate(df.columns[:25])]
                info["shape"] = list(df.shape)
                info["cols"] = list(df.columns)
                print(f"=== {p} ({size_kb} KB, {df.shape[0]}x{df.shape[1]}) ===")
                print(f"  cols: {', '.join(cols)}")
                if max_rows > 0 and len(df) > 0:
                    for row in df.head(max_rows).to_dict(orient="records"):
                        compact = {k: v for k, v in list(row.items())[:8] if str(v) != "nan"}
                        print(f"  sample: {compact}")
            elif ext == ".json":
                with open(p, encoding="utf-8") as fh:
                    raw = json.load(fh)
                kind = f"list[{len(raw)}]" if isinstance(raw, list) else f"dict({list(raw.keys())[:10]})"
                info["structure"] = kind
                print(f"=== {p} ({size_kb} KB, JSON {kind}) ===")
            else:
                print(f"=== {p} ({size_kb} KB) ===")
        except Exception as exc:
            info["error"] = str(exc)
            print(f"=== {p} ({size_kb} KB) — inspect error: {exc} ===")
        summary[p] = info
    return summary
