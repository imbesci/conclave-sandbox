"""What the formula audit knows about the file it reads (`FormulaFindings`) and the XML part it is in (`XmlPartAudit`)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from sandbox_mcp.office.audit.limits import _MAX_DEFERRED_FORMULAS
from sandbox_mcp.office.audit.pivot_names import _NameUnion
from sandbox_mcp.office.audit.violations import _FirstViolationError
from sandbox_mcp.office.sanitizing.relationships import _local_name


@dataclass
class FormulaFindings:
    """Names, formulas and violations met so far, shared by every XML part of one file."""

    stop_on_violation: bool = False
    violations: list[dict[str, Any]] = field(default_factory=list)
    defined_entries: list[tuple[str, str, str]] = field(default_factory=list)
    declared_names: set[str] = field(default_factory=set)
    declared_names_lower: set[str] = field(default_factory=set)
    safe_names: set[str] = field(default_factory=set)
    safe_names_lower: set[str] = field(default_factory=set)
    deferred_formulas: list[tuple[str, str | None, str, str]] = field(default_factory=list)
    seen_deferred: set[tuple[str, str]] = field(default_factory=set)
    pivot_field_names_lower: set[str] = field(default_factory=set)
    pivot_item_names_lower: set[str] = field(default_factory=set)
    seen_tags: set[Any] = field(default_factory=set)
    seen_attrs: set[Any] = field(default_factory=set)
    seen_ns_prefixes: set[str] = field(default_factory=set)
    seen_ns_uris: set[str] = field(default_factory=set)

    def forget_what_was_seen(self) -> None:
        """Start the next part with fresh limits on distinct names and with every formula to defer again."""
        self.seen_deferred = set()
        self.seen_tags = set()
        self.seen_attrs = set()
        self.seen_ns_prefixes = set()
        self.seen_ns_uris = set()


class XmlPartAudit:
    """Where the audit is inside one XML part. The names and formulas are those of the whole file."""

    def __init__(self, name: str, findings: FormulaFindings) -> None:
        self.name = name
        self.findings = findings
        self.defined_entries = findings.defined_entries
        self.declared_names = findings.declared_names
        self.declared_names_lower = findings.declared_names_lower
        self.safe_names = findings.safe_names
        self.safe_names_lower = findings.safe_names_lower
        self.deferred_formulas = findings.deferred_formulas
        self.seen_deferred = findings.seen_deferred
        self.seen_attrs = findings.seen_attrs
        self.formula_attr_keys: set[Any] = {ak for ak in findings.seen_attrs if _local_name(ak) == "formula"}
        self.pivot_allowed = _NameUnion(
            findings.safe_names_lower, findings.pivot_field_names_lower, findings.pivot_item_names_lower
        )
        self.ancestors: list[tuple[str, str, str | None]] = []
        self.in_text_el_depth = 0
        self.text_el_children = 0
        self.odf_script_depth = 0
        self.odf_script_has_content = False
        self.word_ins_depth = 0
        self.word_del_depth = 0
        self.word_p_stacks: list[list[list[Any]]] = []

    def report(self, violation: dict[str, Any]) -> None:
        self.findings.violations.append(violation)
        if self.findings.stop_on_violation:
            raise _FirstViolationError

    def defer(self, kind: str, cell_ref: str | None, expr: str, kept_expr: str) -> None:
        """Keep a formula with names not known yet, to check once every part has been read."""
        key = (kind, expr)
        if key in self.seen_deferred:
            return
        if len(self.deferred_formulas) >= _MAX_DEFERRED_FORMULAS:
            self.report({"kind": kind, "part": self.name, "reason": "too many unresolved formula references"})
        self.seen_deferred.add(key)
        self.deferred_formulas.append((kind, cell_ref, self.name, kept_expr))
