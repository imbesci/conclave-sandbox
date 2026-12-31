from __future__ import annotations

from collections.abc import Iterable
from typing import Any


def _tabularize(data: Any, headers: list[str] | None = None) -> tuple[list[str], list[list[Any]]]:
    """Normalize a DataFrame, Series, column dict, list of dicts, or list of sequences into ``(headers, rows)``."""
    if hasattr(data, "to_frame") and not hasattr(data, "columns"):
        data = data.to_frame()
    if hasattr(data, "columns") and hasattr(data, "itertuples") and hasattr(data, "values"):
        frame = data
        idx = getattr(frame, "index", None)
        if headers is None and idx is not None:
            idx_type = type(idx).__name__
            if idx_type == "MultiIndex":
                idx_names = list(getattr(idx, "names", ()))
                has_name = any(n is not None for n in idx_names)
                has_non_int = any(
                    getattr(getattr(lvl, "dtype", None), "kind", "O") not in ("i", "u")
                    for lvl in getattr(idx, "levels", ())
                )
                should_reset = has_name or has_non_int
            elif idx_type == "RangeIndex":
                should_reset = getattr(idx, "name", None) is not None
            else:
                has_name = getattr(idx, "name", None) is not None
                dtype_kind = getattr(getattr(idx, "dtype", None), "kind", "O")
                should_reset = has_name or (len(idx) > 0 and dtype_kind not in ("i", "u"))
            if should_reset:
                existing_cols = set(frame.columns)
                if idx_type == "MultiIndex":
                    keep_levels: list[int] = []
                    for k, nm in enumerate(getattr(idx, "names", ())):
                        if nm is not None and nm in existing_cols:
                            try:
                                if list(idx.get_level_values(k)) == list(frame[nm]):
                                    continue
                            except Exception:
                                pass
                        keep_levels.append(k)
                    if keep_levels:
                        drop_levels = [
                            k for k in range(len(getattr(idx, "names", ()))) if k not in keep_levels
                        ]
                        frame = frame.copy()
                        if drop_levels:
                            frame.index = frame.index.droplevel(drop_levels)
                        used = set(existing_cols)
                        if type(frame.index).__name__ == "MultiIndex":
                            new_names: list[str] = []
                            for k, nm in enumerate(getattr(frame.index, "names", ())):
                                cand = str(nm) if nm is not None else f"level_{k}"
                                base = cand
                                n_i = 2
                                while cand in used:
                                    cand = f"{base}_{n_i}"
                                    n_i += 1
                                used.add(cand)
                                new_names.append(cand)
                            frame.index = frame.index.set_names(new_names)
                        else:
                            nm = getattr(frame.index, "name", None)
                            if nm is not None and nm in existing_cols:
                                cand = f"{nm}_index"
                                n_i = 2
                                while cand in existing_cols:
                                    cand = f"{nm}_index_{n_i}"
                                    n_i += 1
                                frame.index = frame.index.rename(cand)
                        frame = frame.reset_index()
                else:
                    nm = getattr(idx, "name", None)
                    if nm is not None and nm in existing_cols:
                        try:
                            same_col = list(idx) == list(frame[nm])
                        except Exception:
                            same_col = False
                        if not same_col:
                            cand = f"{nm}_index"
                            n_i = 2
                            while cand in existing_cols:
                                cand = f"{nm}_index_{n_i}"
                                n_i += 1
                            frame = frame.copy()
                            frame.index = frame.index.rename(cand)
                            frame = frame.reset_index()
                    else:
                        if nm is None and "index" in existing_cols:
                            cand = "index_1"
                            n_i = 2
                            while cand in existing_cols:
                                cand = f"index_{n_i}"
                                n_i += 1
                            frame = frame.copy()
                            frame.index = frame.index.rename(cand)
                        frame = frame.reset_index()
        cols = [str(c) for c in (headers if headers is not None else list(frame.columns))]
        rows = [list(r) for r in frame.itertuples(index=False, name=None)]
        return cols, rows
    if isinstance(data, dict):
        raw_keys = list(headers) if headers is not None else list(data.keys())
        str_map = {str(k): k for k in data}
        cols = [str(k) for k in raw_keys]
        col_vals: list[list[Any]] = []
        for k in raw_keys:
            val = data[k] if k in data else data.get(str_map.get(str(k)))
            if isinstance(val, Iterable) and not isinstance(val, (str, bytes, bytearray, dict)):
                col_vals.append(list(val))
            else:
                col_vals.append([val])
        n_rows = max((len(v) for v in col_vals), default=0)
        rows = [
            [col_vals[j][i] if i < len(col_vals[j]) else None for j in range(len(cols))]
            for i in range(n_rows)
        ]
        return cols, rows
    seq = list(data) if data is not None else []
    if not seq:
        return list(headers or []), []
    if isinstance(seq[0], dict):
        cols = list(headers) if headers is not None else list(dict.fromkeys(k for d in seq for k in d))
        rows = [[d.get(c) for c in cols] for d in seq]
        return [str(c) for c in cols], rows
    rows = [list(r) for r in seq]
    cols = [str(h) for h in headers] if headers is not None else [f"Col {i + 1}" for i in range(len(rows[0]))]
    return cols, rows
