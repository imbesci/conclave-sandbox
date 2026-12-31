from __future__ import annotations

import io
import zipfile

from lxml import etree as LET

from sandbox_mcp.office.provenance import DeliverableProvenance
from sandbox_mcp.office.xml_basics import _parse_xml, _to_xml_bytes, strip_xml_ctrl
from sandbox_mcp.office.xml_names import (
    _NS_CP,
    _NS_CT,
    _NS_CUSTOM,
    _NS_DC,
    _NS_DCTERMS,
    _NS_REL,
    _NS_VT,
    _NS_XSI,
    _REL_COMMENTS,
    _REL_CORE_PROPS,
    _REL_CUSTOM_PROPS,
    _REL_NOTES_MASTER,
    _REL_NOTES_SLIDE,
)


def _ensure_content_type_override(ct_bytes: bytes, part_name: str, content_type: str) -> bytes:
    root = _parse_xml(ct_bytes)
    normalized = part_name if part_name.startswith("/") else f"/{part_name}"
    for child in root.findall(f"{{{_NS_CT}}}Override"):
        if child.get("PartName") == normalized:
            child.set("ContentType", content_type)
            return _to_xml_bytes(root)
    ov = LET.SubElement(root, f"{{{_NS_CT}}}Override")
    ov.set("PartName", normalized)
    ov.set("ContentType", content_type)
    return _to_xml_bytes(root)


def _remove_content_type_override(ct_bytes: bytes, part_name: str) -> bytes:
    root = _parse_xml(ct_bytes)
    normalized = part_name if part_name.startswith("/") else f"/{part_name}"
    for child in list(root.findall(f"{{{_NS_CT}}}Override")):
        if child.get("PartName") == normalized:
            root.remove(child)
    return _to_xml_bytes(root)


def _ensure_relationship(
    rels_bytes: bytes,
    rel_type: str,
    target: str,
    *,
    target_mode: str | None = None,
) -> tuple[bytes, str]:
    root = _parse_xml(rels_bytes)
    used_nums: set[int] = set()
    for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
        rid = rel.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used_nums.add(int(rid[3:]))
        if rel.get("Type") == rel_type and rel.get("Target") == target:
            return _to_xml_bytes(root), rid
    if rel_type in (_REL_CORE_PROPS, _REL_CUSTOM_PROPS, _REL_COMMENTS, _REL_NOTES_SLIDE, _REL_NOTES_MASTER):
        for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
            if rel.get("Type") == rel_type:
                rel.set("Target", target)
                return _to_xml_bytes(root), rel.get("Id", "")
    next_n = 1
    while next_n in used_nums:
        next_n += 1
    new_rid = f"rId{next_n}"
    el = LET.SubElement(root, f"{{{_NS_REL}}}Relationship")
    el.set("Id", new_rid)
    el.set("Type", rel_type)
    el.set("Target", target)
    if target_mode:
        el.set("TargetMode", target_mode)
    return _to_xml_bytes(root), new_rid


def _merge_core_props_xml(
    existing_bytes: bytes | None,
    title: str | None,
    subject: str,
    keywords: str,
    created_iso: str,
) -> bytes:
    if existing_bytes:
        try:
            root = _parse_xml(existing_bytes)
        except Exception:
            root = LET.Element(
                f"{{{_NS_CP}}}coreProperties",
                nsmap={"cp": _NS_CP, "dc": _NS_DC, "dcterms": _NS_DCTERMS, "xsi": _NS_XSI},
            )
    else:
        root = LET.Element(
            f"{{{_NS_CP}}}coreProperties",
            nsmap={"cp": _NS_CP, "dc": _NS_DC, "dcterms": _NS_DCTERMS, "xsi": _NS_XSI},
        )

    def _set_text(
        tag: str, val: str, attrib: dict[str, str] | None = None, *, keep_existing: bool = False
    ) -> None:
        el = root.find(tag)
        if el is not None and keep_existing and (el.text or "").strip():
            return
        if el is None:
            el = LET.SubElement(root, tag, attrib or {})
        el.text = strip_xml_ctrl(val)

    if title is not None:
        _set_text(f"{{{_NS_DC}}}title", title)
    else:
        _set_text(f"{{{_NS_DC}}}title", "Conclave Office Document", keep_existing=True)
    _set_text(f"{{{_NS_DC}}}creator", "Conclave Verified Sandbox (Extend-HQ)", keep_existing=True)
    _set_text(f"{{{_NS_CP}}}lastModifiedBy", "Conclave Verified Sandbox (Extend-HQ)")
    _set_text(f"{{{_NS_DC}}}subject", subject)
    _set_text(f"{{{_NS_CP}}}keywords", keywords)
    _set_text(
        f"{{{_NS_DCTERMS}}}created",
        created_iso,
        {f"{{{_NS_XSI}}}type": "dcterms:W3CDTF"},
        keep_existing=True,
    )
    return _to_xml_bytes(root)


def _merge_custom_props_xml(
    existing_bytes: bytes | None,
    prov: DeliverableProvenance,
    template: str,
    processor: str,
    *,
    preserve_mip_only: bool = False,
    extra_props: dict[str, str] | None = None,
    remove_props: set[str] | None = None,
) -> bytes:
    """Merge Conclave provenance properties into existing `docProps/custom.xml` WITHOUT deleting MIP/Purview
    `MSIP_Label_*` sensitivity labels or customer metadata (H5). When `preserve_mip_only=True` (template-backed
    creation), only `MSIP_Label_*` sensitivity labels are carried forward from the source template (M2)."""
    conclave_props = [
        ("ConclaveSpaceId", prov.space_id),
        ("ConclaveEpoch", str(prov.epoch)),
        ("ConclaveTaskId", prov.task_id),
        ("ConclaveRootTaskId", prov.root_task_id),
        ("ConclaveTemplate", template),
        ("ConclaveProcessor", processor),
        ("ConclaveSources", ", ".join(prov.sources)),
        ("ConclaveWatermark", prov.watermark),
        ("ConclaveGeneratedAt", prov.generated_at),
    ]
    if extra_props:
        for ek, ev in extra_props.items():
            conclave_props.append((str(ek), str(ev)))
    conclave_names = {k for k, _ in conclave_props} | (set(remove_props) if remove_props else set())

    if existing_bytes:
        try:
            root = _parse_xml(existing_bytes)
        except Exception:
            root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})
    else:
        root = LET.Element(f"{{{_NS_CUSTOM}}}Properties", nsmap={None: _NS_CUSTOM, "vt": _NS_VT})

    max_pid = 1
    for prop in list(root):
        pname = prop.get("name") or ""
        if pname in conclave_names or (preserve_mip_only and not pname.startswith("MSIP_Label_")):
            root.remove(prop)
            continue
        pid_s = prop.get("pid", "")
        if pid_s.isdigit():
            max_pid = max(max_pid, int(pid_s))

    next_pid = max_pid + 1
    for name, val in conclave_props:
        prop = LET.SubElement(
            root,
            f"{{{_NS_CUSTOM}}}property",
            {"fmtid": "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", "pid": str(next_pid), "name": name},
        )
        next_pid += 1
        lp = LET.SubElement(prop, f"{{{_NS_VT}}}lpwstr")
        lp.text = strip_xml_ctrl(val)

    return _to_xml_bytes(root)


def _extract_file_custom_properties(
    data: bytes = b"", *, max_items: int | None = None, parts: dict[str, bytes] | None = None
) -> dict[str, str]:
    """Read raw `docProps/custom.xml` from an input file or pre-read `parts` dict (unverified file metadata)."""
    try:
        if parts is not None:
            raw_xml = parts.get("docProps/custom.xml")
            if raw_xml is None:
                return {}
            root = _parse_xml(raw_xml)
        else:
            if data[:4] != b"PK\x03\x04":
                return {}
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                if "docProps/custom.xml" not in zf.namelist():
                    return {}
                root = _parse_xml(zf.read("docProps/custom.xml"))
    except Exception:
        return {}
    out: dict[str, str] = {}
    for prop in root:
        if max_items is not None and len(out) >= max_items:
            break
        name = prop.get("name")
        if name and len(prop) > 0 and prop[0].text is not None:
            k = name[:100] if max_items is not None else name
            v = prop[0].text[:200] if max_items is not None else prop[0].text
            out[k] = v
    return out
