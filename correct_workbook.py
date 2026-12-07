"""Reorder misaligned tabs/columns in an xlsx without changing cell data or styles.

Only moves existing tabs and columns into the reference order. Missing/extra/renamed
items are left alone. Edits are surgical inside the xlsx zip so cell values, number
formats, fonts, fills, and shared styles stay as they were.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections import Counter
from typing import IO, Union
from xml.etree import ElementTree as ET

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from schema_compare import normalize_tab_name, read_structure

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

ET.register_namespace("", MAIN_NS)
ET.register_namespace("r", REL_NS)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
ET.register_namespace("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
ET.register_namespace("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")


def _qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _tag_headers(cols: list[str]) -> list[tuple[str, int]]:
    seen: dict[str, int] = {}
    out = []
    for c in cols:
        seen[c] = seen.get(c, 0) + 1
        out.append((c, seen[c]))
    return out


def column_permutation(ref_cols: list[str], up_cols: list[str]) -> list[int] | None:
    """If uploaded columns are a permutation of reference columns, return source indices
    for each destination position. Otherwise return None (not a pure realignment).
    """
    if Counter(ref_cols) != Counter(up_cols):
        return None
    if ref_cols == up_cols:
        return None
    up_tags = _tag_headers(up_cols)
    pos = {tag: i for i, tag in enumerate(up_tags)}
    order = [pos[tag] for tag in _tag_headers(ref_cols)]
    return order


def tab_permutation(ref_tabs: list[dict], up_tabs: list[dict]) -> list[int] | None:
    """If uploaded tabs (by key) are a permutation of reference tabs, return source indices
    for each destination position. Extra uploaded tabs are appended in original order.
    Returns None when no tab move is needed.
    """
    used = set()
    order: list[int] = []
    for ref in ref_tabs:
        idx = next(
            (i for i, t in enumerate(up_tabs)
             if i not in used and t["key"] == ref["key"]),
            None,
        )
        if idx is None:
            idx = next(
                (i for i, t in enumerate(up_tabs)
                 if i not in used
                 and t["key"].casefold() == ref["key"].casefold()),
                None,
            )
        if idx is None:
            continue
        order.append(idx)
        used.add(idx)
    extras = [i for i in range(len(up_tabs)) if i not in used]
    full = order + extras
    if full == list(range(len(up_tabs))):
        return None
    return full


def build_correction_plan(reference_tabs: list[dict], uploaded_tabs: list[dict]) -> dict:
    """Describe which tabs/columns can be realigned by moving only."""
    actions: list[str] = []
    sheet_order = tab_permutation(reference_tabs, uploaded_tabs)
    if sheet_order is not None:
        names = [uploaded_tabs[i]["name"] for i in sheet_order]
        actions.append(
            "Reorder tabs to: " + " → ".join(normalize_tab_name(n) for n in names)
        )

    column_fixes: dict[str, list[int]] = {}
    up_by_key = {t["key"]: t for t in uploaded_tabs}
    # Prefer exact key; fall back is unnecessary here because keys are already normalized.
    for ref in reference_tabs:
        up = up_by_key.get(ref["key"])
        if up is None:
            up = next(
                (t for t in uploaded_tabs
                 if t["key"].casefold() == ref["key"].casefold()),
                None,
            )
        if up is None:
            continue
        perm = column_permutation(ref["columns"], up["columns"])
        if perm is None:
            continue
        column_fixes[up["name"]] = perm
        moved = [
            f"{up['columns'][src]!r}: {get_column_letter(src + 1)}→{get_column_letter(dest + 1)}"
            for dest, src in enumerate(perm)
            if src != dest and up["columns"][src].strip() != ""
        ]
        preview = ", ".join(moved[:8]) + ("…" if len(moved) > 8 else "")
        actions.append(f"Reorder columns on '{up['name']}'" + (f" ({preview})" if preview else ""))

    return {
        "can_correct": bool(actions),
        "sheet_order": sheet_order,
        "column_fixes": column_fixes,
        "actions": actions,
    }


_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")
_RANGE_RE = re.compile(
    r"^(\$?)([A-Za-z]+)(\$?)(\d+)(?::(\$?)([A-Za-z]+)(\$?)(\d+))?$"
)


def _map_col_letter(letter: str, col_map: dict[int, int]) -> str:
    old = column_index_from_string(letter)
    new = col_map.get(old, old)
    return get_column_letter(new)


def _map_cell_ref(ref: str, col_map: dict[int, int]) -> str:
    m = _CELL_REF_RE.match(ref)
    if not m:
        return ref
    return f"{_map_col_letter(m.group(1), col_map)}{m.group(2)}"


def _map_range(ref: str, col_map: dict[int, int]) -> str:
    m = _RANGE_RE.match(ref)
    if not m:
        return ref
    a1 = f"{m.group(1)}{_map_col_letter(m.group(2), col_map)}{m.group(3)}{m.group(4)}"
    if m.group(6) is None:
        return a1
    a2 = f"{m.group(5)}{_map_col_letter(m.group(6), col_map)}{m.group(7)}{m.group(8)}"
    return f"{a1}:{a2}"


def _col_map_from_perm(perm: list[int]) -> dict[int, int]:
    """perm[dest]=src (0-based) → map old 1-based column → new 1-based column."""
    return {src + 1: dest + 1 for dest, src in enumerate(perm)}


def _reorder_sheet_columns_xml(xml_bytes: bytes, perm: list[int]) -> bytes:
    col_map = _col_map_from_perm(perm)
    if all(old == new for old, new in col_map.items()):
        return xml_bytes

    # Preserve XML declaration / encoding if present.
    decl = b""
    if xml_bytes.startswith(b"<?xml"):
        end = xml_bytes.find(b"?>")
        if end != -1:
            decl = xml_bytes[: end + 2] + b"\n"

    root = ET.fromstring(xml_bytes)

    sheet_data = None
    for child in root:
        if _local(child.tag) == "sheetData":
            sheet_data = child
            break

    if sheet_data is not None:
        for row in list(sheet_data):
            if _local(row.tag) != "row":
                continue
            cells = [c for c in list(row) if _local(c.tag) == "c"]
            if not cells:
                continue
            for c in cells:
                row.remove(c)
            remapped = []
            for c in cells:
                ref = c.get("r")
                if ref:
                    letter, ridx = coordinate_from_string(ref)
                    old_i = column_index_from_string(letter)
                    new_i = col_map.get(old_i, old_i)
                    c.set("r", f"{get_column_letter(new_i)}{ridx}")
                remapped.append(c)
            remapped.sort(
                key=lambda c: column_index_from_string(coordinate_from_string(c.get("r"))[0])
                if c.get("r") else 0
            )
            for c in remapped:
                row.append(c)

    # Remap structural refs that name columns (leave cell payloads untouched).
    for el in root.iter():
        tag = _local(el.tag)
        if tag == "dimension":
            ref = el.get("ref")
            if ref:
                el.set("ref", _map_range(ref, col_map))
        elif tag == "mergeCell":
            ref = el.get("ref")
            if ref:
                el.set("ref", _map_range(ref, col_map))
        elif tag == "autoFilter":
            ref = el.get("ref")
            if ref:
                el.set("ref", _map_range(ref, col_map))
        elif tag == "hyperlink":
            ref = el.get("ref")
            if ref:
                el.set("ref", _map_range(ref, col_map))
        elif tag == "col":
            # Remap individual column width records when they span a single column.
            mn = el.get("min")
            mx = el.get("max")
            if mn and mx and mn == mx:
                old = int(mn)
                if old in col_map:
                    new = str(col_map[old])
                    el.set("min", new)
                    el.set("max", new)

    # Keep single-column <col> entries ordered by min for cleanliness.
    cols_el = next((c for c in root if _local(c.tag) == "cols"), None)
    if cols_el is not None:
        col_children = [c for c in list(cols_el) if _local(c.tag) == "col"]
        for c in col_children:
            cols_el.remove(c)
        col_children.sort(key=lambda c: int(c.get("min") or 0))
        for c in col_children:
            cols_el.append(c)

    out = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return decl + out if decl else out


def _reorder_workbook_sheets_xml(workbook_xml: bytes, name_order: list[str]) -> bytes:
    decl = b""
    if workbook_xml.startswith(b"<?xml"):
        end = workbook_xml.find(b"?>")
        if end != -1:
            decl = workbook_xml[: end + 2] + b"\n"

    root = ET.fromstring(workbook_xml)
    sheets_el = next((c for c in root if _local(c.tag) == "sheets"), None)
    if sheets_el is None:
        return workbook_xml

    sheet_els = [c for c in list(sheets_el) if _local(c.tag) == "sheet"]
    by_name = {c.get("name"): c for c in sheet_els}
    if set(name_order) != set(by_name):
        # Don't touch the file if names don't line up exactly.
        return workbook_xml

    for c in sheet_els:
        sheets_el.remove(c)
    for name in name_order:
        sheets_el.append(by_name[name])

    out = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return decl + out if decl else out


def _workbook_sheet_targets(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """Return [(sheet_name, worksheet_zip_path), ...] in current workbook order."""
    wb = z.read("xl/workbook.xml")
    root = ET.fromstring(wb)
    sheets_el = next(c for c in root if _local(c.tag) == "sheets")
    rid_to_name = {}
    for sh in sheets_el:
        if _local(sh.tag) != "sheet":
            continue
        rid = sh.get(_qn(REL_NS, "id")) or sh.get("id")
        rid_to_name[rid] = sh.get("name")

    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels:
        if _local(rel.tag) != "Relationship":
            continue
        rid_to_target[rel.get("Id")] = rel.get("Target")

    ordered = []
    for sh in sheets_el:
        if _local(sh.tag) != "sheet":
            continue
        rid = sh.get(_qn(REL_NS, "id"))
        target = rid_to_target[rid]
        path = "xl/" + target.lstrip("/")
        if target.startswith("/"):
            path = target.lstrip("/")
        elif not target.startswith("xl/"):
            # Target is relative to xl/
            path = "xl/" + target
        else:
            path = target
        # Normalize ../ etc. — workbook targets are usually "worksheets/sheetN.xml"
        if path.startswith("xl/worksheets/"):
            pass
        elif path.startswith("worksheets/"):
            path = "xl/" + path
        ordered.append((sh.get("name"), path))
    return ordered


def correct_workbook(
    source: Union[str, IO[bytes], bytes],
    reference_tabs: list[dict],
) -> tuple[bytes, dict]:
    """Return (corrected_xlsx_bytes, plan). Raises ValueError if nothing to correct."""
    if isinstance(source, (bytes, bytearray)):
        raw = bytes(source)
    elif hasattr(source, "read"):
        raw = source.read()
        if isinstance(source, io.BytesIO):
            source.seek(0)
    else:
        with open(source, "rb") as fh:
            raw = fh.read()

    uploaded = read_structure(io.BytesIO(raw))
    plan = build_correction_plan(reference_tabs, uploaded)
    if not plan["can_correct"]:
        raise ValueError(
            "No misaligned tabs/columns to correct by reordering only "
            "(missing, extra, or renamed items cannot be fixed this way)."
        )

    sheet_order_idx = plan["sheet_order"]
    column_fixes: dict[str, list[int]] = plan["column_fixes"]

    in_buf = io.BytesIO(raw)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        name_to_path = dict(_workbook_sheet_targets(zin))
        path_to_new_xml: dict[str, bytes] = {}

        for sheet_name, perm in column_fixes.items():
            path = name_to_path.get(sheet_name)
            if path is None:
                continue
            path_to_new_xml[path] = _reorder_sheet_columns_xml(zin.read(path), perm)

        new_workbook = None
        if sheet_order_idx is not None:
            new_names = [uploaded[i]["name"] for i in sheet_order_idx]
            new_workbook = _reorder_workbook_sheets_xml(zin.read("xl/workbook.xml"), new_names)

        # Preserve original member order, timestamps, and compression.
        for info in zin.infolist():
            name = info.filename
            data = zin.read(name)
            if name == "xl/workbook.xml" and new_workbook is not None:
                data = new_workbook
            elif name in path_to_new_xml:
                data = path_to_new_xml[name]
            new_info = zipfile.ZipInfo(filename=name, date_time=info.date_time)
            new_info.compress_type = info.compress_type
            new_info.external_attr = info.external_attr
            new_info.create_system = info.create_system
            zout.writestr(new_info, data)

    return out_buf.getvalue(), plan


def correction_summary(plan: dict) -> str:
    if not plan.get("actions"):
        return "Nothing to correct by reordering."
    return "\n".join(f"• {a}" for a in plan["actions"])
