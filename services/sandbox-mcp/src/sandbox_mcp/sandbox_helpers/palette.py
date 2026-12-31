from __future__ import annotations

PALETTE = [
    "#1B365D",
    "#2B6CB0",
    "#0F766E",
    "#B45309",
    "#BE123C",
    "#475569",
    "#6D28D9",
    "#047857",
]


_THEMES: dict[str, dict[str, str]] = {
    "navy": {
        "primary": "1B365D",
        "accent": "2B6CB0",
        "header_fg": "FFFFFF",
        "zebra": "F8FAFC",
        "total_bg": "EEF2F6",
        "kpi_bg": "F1F5F9",
        "border": "CBD5E1",
        "text": "0F172A",
        "muted": "64748B",
    },
    "slate": {
        "primary": "1E293B",
        "accent": "334155",
        "header_fg": "FFFFFF",
        "zebra": "F8FAFC",
        "total_bg": "F1F5F9",
        "kpi_bg": "F1F5F9",
        "border": "CBD5E1",
        "text": "0F172A",
        "muted": "64748B",
    },
    "forest": {
        "primary": "14532D",
        "accent": "15803D",
        "header_fg": "FFFFFF",
        "zebra": "F0FDF4",
        "total_bg": "DCFCE7",
        "kpi_bg": "F0FDF4",
        "border": "BBF7D0",
        "text": "0F172A",
        "muted": "475569",
    },
}


EXCEL_FORMATS: dict[str, str] = {
    "$": '$#,##0;($#,##0);"-"',
    "$0": '$#,##0;($#,##0);"-"',
    "$2": '$#,##0.00;($#,##0.00);"-"',
    "$M": '$#,##0.0;($#,##0.0);"-"',
    "$K": '$#,##0.0;($#,##0.0);"-"',
    "$B": '$#,##0.00;($#,##0.00);"-"',
    "%": "0.0%",
    "%0": "0%",
    "%2": "0.00%",
    "%pts": '0.0"%"',
    "%pts0": '0"%"',
    "bps": '#,##0" bps"',
    "x": '0.0"x"',
    "x2": '0.00"x"',
    "int": '#,##0;(#,##0);"-"',
    "dec": '#,##0.00;(#,##0.00);"-"',
    "dec1": '#,##0.0;(#,##0.0);"-"',
    "date": "yyyy-mm-dd",
}
