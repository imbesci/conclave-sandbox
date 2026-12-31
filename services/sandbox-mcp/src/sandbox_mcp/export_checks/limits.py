from __future__ import annotations

import re

_XML_ENC_RE = re.compile(rb'encoding\s*=\s*["\']([A-Za-z0-9._-]+)["\']', re.IGNORECASE)


MAX_ZIP_SCAN_DEPTH = 4


_SCAN_CHUNK_BYTES = 262_144


_SCAN_OVERLAP_BYTES = 4_096


_EXPORT_MAX_ENTRIES = 10_000


_EXPORT_MAX_ENTRY_BYTES = 60_000_000


_EXPORT_MAX_TOTAL_BYTES = 120_000_000


_EXPORT_MAX_NESTED_BYTES = 20_000_000


_EXPORT_MAX_RATIO = 500


_EXPORT_AUDIT_TIMEOUT_SECONDS = 25.0


_MAX_TAR_META_GAP = 131_072


_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


_DISALLOWED_BINARY_EXCEL_EXTS = frozenset({".xlsb", ".xls", ".xlt", ".xla"})


_OOXML_EXPORT_EXTS = frozenset(
    {
        ".xlsx",
        ".xlsm",
        ".xltx",
        ".xltm",
        ".xlsb",
        ".ods",
        ".odt",
        ".odp",
        ".odg",
        ".fods",
        ".fodt",
        ".fodp",
        ".fodg",
        ".docx",
        ".docm",
        ".pptx",
        ".pptm",
        ".potx",
        ".potm",
    }
)


_ARCHIVE_EXPORT_EXTS = frozenset({".zip", ".tar", ".tgz", ".gz", ".bz2", ".xz"})
