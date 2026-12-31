"""The packages that are sent into a sandbox as one file must mean the same there as they do here."""

import ast
import builtins
import symtable
from collections import defaultdict
from collections.abc import Iterator

import pytest
from sandbox_mcp.shipped_source import SHIPPED_PACKAGES, _package_files, _package_folder, shipped_source


def _defined_names(tree: ast.Module) -> Iterator[tuple[str, ast.stmt]]:
    for node in tree.body:
        if isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef | ast.ClassDef):
            yield node.name, node
        elif isinstance(node, ast.Assign | ast.AnnAssign):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            yield from ((target.id, node) for target in targets if isinstance(target, ast.Name))


@pytest.mark.parametrize("package", SHIPPED_PACKAGES)
def test_no_two_files_of_a_package_use_one_name_for_different_things(package: str) -> None:
    meanings: dict[str, set[str]] = defaultdict(set)
    for source in _package_files(_package_folder(package), package).values():
        for name, node in _defined_names(ast.parse(source)):
            meanings[name].add(ast.dump(node))
    assert [name for name, found in meanings.items() if len(found) > 1] == []


@pytest.mark.parametrize("package", SHIPPED_PACKAGES)
def test_a_package_does_not_rename_what_it_imports_from_itself(package: str) -> None:
    renamed = [
        alias.asname
        for source in _package_files(_package_folder(package), package).values()
        for node in ast.walk(ast.parse(source))
        if isinstance(node, ast.ImportFrom) and f"{node.module}.".startswith(f"{package}.")
        for alias in node.names
        if alias.asname and alias.asname != alias.name
    ]
    assert renamed == []


def _global_names(table: symtable.SymbolTable) -> Iterator[str]:
    for symbol in table.get_symbols():
        if symbol.is_global() and symbol.is_referenced():
            yield symbol.get_name()
    for child in table.get_children():
        yield from _global_names(child)


@pytest.mark.parametrize("package", SHIPPED_PACKAGES)
def test_every_name_a_shipped_file_uses_exists_in_it(package: str) -> None:
    table = symtable.symtable(shipped_source(package), f"{package}.py", "exec")
    known = {
        symbol.get_name() for symbol in table.get_symbols() if symbol.is_assigned() or symbol.is_imported()
    }
    known |= {symbol.get_name() for symbol in table.get_symbols() if symbol.is_namespace()}
    known |= {*dir(builtins), "__file__", "__name__"}
    assert sorted(set(_global_names(table)) - known) == []


@pytest.mark.parametrize("package", ["sandbox_mcp.py_worker", "sandbox_mcp.sandbox_helpers"])
def test_a_package_loads_as_text_that_python_does_not_know_as_a_module(package: str) -> None:
    """A dataclass, for one, looks up its own module in `sys.modules`, and would break here."""
    exec(compile(shipped_source(package), "<sandbox>", "exec"), {"__name__": "not_a_known_module"})
