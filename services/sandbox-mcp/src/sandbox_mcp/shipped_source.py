"""Turns a package of this service into the one file that is sent into a sandbox.

A sandbox has none of this service's code. What runs inside it (the Python worker, the file operations, the Office
processor and the helpers for the agent's own code) is sent along as source text, one module per package. Here the
files of such a package are put one after the other, each after the files it imports, without the imports between them.
"""

from __future__ import annotations

import ast
import functools
import importlib.util
from pathlib import Path

SHIPPED_PACKAGES = (
    "sandbox_mcp.backends.fs_ops",
    "sandbox_mcp.office",
    "sandbox_mcp.office_worker",
    "sandbox_mcp.pptx_builder",
    "sandbox_mcp.pptx_icons",
    "sandbox_mcp.pptx_qa",
    "sandbox_mcp.pptx_render",
    "sandbox_mcp.pptx_templates",
    "sandbox_mcp.py_worker",
    "sandbox_mcp.sandbox_helpers",
)
_FUTURE = "from __future__ import annotations"


def _inside(module: str, package: str) -> bool:
    return module == package or module.startswith(f"{package}.")


def _shipped_package(module: str) -> str | None:
    return next((name for name in SHIPPED_PACKAGES if _inside(module, name)), None)


def _package_folder(package: str) -> Path:
    spec = importlib.util.find_spec(package)
    assert spec is not None and spec.origin is not None
    return Path(spec.origin).parent


def _package_files(folder: Path, package: str) -> dict[str, str]:
    found = {}
    for path in sorted(folder.rglob("*.py")):
        if path.name != "__init__.py":
            name = ".".join((package, *path.relative_to(folder).with_suffix("").parts))
            found[name] = path.read_text()
    return found


def _imported_modules(tree: ast.Module) -> list[str]:
    return [node.module for node in tree.body if isinstance(node, ast.ImportFrom) and node.module]


def _in_import_order(trees: dict[str, ast.Module]) -> list[str]:
    ordered: list[str] = []

    def place(name: str) -> None:
        if name in ordered:
            return
        for other in _imported_modules(trees[name]):
            if other in trees:
                place(other)
        ordered.append(name)

    for name in trees:
        place(name)
    return ordered


def _names(node: ast.ImportFrom) -> str:
    return ", ".join(f"{a.name} as {a.asname}" if a.asname else a.name for a in node.names)


def _without_inner_imports(package: str, source: str, tree: ast.Module) -> str:
    lines = source.split("\n")
    imports = [n for n in ast.walk(tree) if isinstance(n, ast.ImportFrom) and n.module]
    for node in sorted(imports, key=lambda n: n.lineno, reverse=True):
        shipped = _shipped_package(node.module)
        if node.module != "__future__" and shipped is None:
            continue
        indent = " " * node.col_offset
        if node.module == "__future__":
            text = []
        elif shipped == package:
            text = [f"{indent}pass"] if indent else []
        else:
            text = [f"{indent}from {shipped} import {_names(node)}"]
        lines[node.lineno - 1 : node.end_lineno] = text
    return "\n".join(lines).strip("\n")


@functools.cache
def shipped_source(package: str) -> str:
    folder = _package_folder(package)
    files = _package_files(folder, package)
    about = (folder / "__init__.py").read_text().strip("\n")
    trees = {name: ast.parse(text) for name, text in files.items()}
    parts = [_without_inner_imports(package, files[name], trees[name]) for name in _in_import_order(trees)]
    return "\n\n\n".join([about, _FUTURE, *parts]) + "\n"
