from __future__ import annotations

import ast
from collections.abc import Iterator
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SOURCE_FOLDERS = ("services",)
SKIPPED_FOLDERS = {"tests", "node_modules", ".venv"}
LIMIT = 100


def source_files() -> Iterator[Path]:
    for folder in SOURCE_FOLDERS:
        for path in (ROOT / folder).rglob("*.py"):
            if not SKIPPED_FOLDERS.intersection(path.relative_to(ROOT).parts):
                yield path


def functions_at_the_limit(path: Path) -> Iterator[str]:
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef):
            lines = (node.end_lineno or node.lineno) - node.lineno + 1
            if lines >= LIMIT:
                yield f"{path.relative_to(ROOT)}:{node.lineno} {node.name} has {lines} lines"


def test_every_function_is_shorter_than_the_limit():
    files = list(source_files())
    assert files
    assert [found for path in files for found in functions_at_the_limit(path)] == []
