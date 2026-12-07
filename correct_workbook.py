"""Move misaligned tabs/columns of an xlsx into the reference positions.

Only existing tabs and whole columns are moved. Edits are made directly on the XML text
(cell references, sheet order, sheet-index attributes), so cell values, styles, namespaces
and every other part of the file stay exactly as they were.
"""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from collections import Counter
from functools import lru_cache
from typing import IO, Union
from xml.sax.saxutils import escape, unescape

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string

from schema_compare import _loose, compare, read_structure

_XML_ENTITIES = {"&quot;": '"', "&apos;": "'"}


class CorrectionError(ValueError):
    pass


# --------------------------------------------------------------------------- planning


def _pair_tabs(reference_tabs: list[dict], uploaded_tabs: list[dict]) -> list[tuple[dict, int | None]]:
    """Same matching rule as schema_compare.compare: exact key first, then case/spacing."""
    used: set[int] = set()
    pairs = []
    for ref in reference_tabs:
        idx = next((i for i, t in enumerate(uploaded_tabs)
                    if i not in used and t["key"] == ref["key"]), None)
        if idx is None:
            idx = next((i for i, t in enumerate(uploaded_tabs)
                        if i not in used and _loose(t["key"]) == _loose(ref["key"])), None)
        if idx is not None:
            used.add(idx)
        pairs.append((ref, idx))
    return pairs


def _tab_order(pairs, n_uploaded: int) -> list[int] | None:
    """new_order[position] = original index. Extra tabs keep their positions."""
    matched = [idx for _, idx in pairs if idx is not None]
    new_order = list(range(n_uploaded))
    for slot, idx in zip(sorted(matched), matched):
        new_order[slot] = idx
    return None if new_order == list(range(n_uploaded)) else new_order


def _tagged(cols: list[str]) -> list[tuple[str, int]]:
    seen: Counter = Counter()
    out = []
    for c in cols:
        seen[c] += 1
        out.append((c, seen[c]))
    return out


def _pure_permutation(ref_cols: list[str], up_cols: list[str]) -> list[int] | None:
    if ref_cols == up_cols or Counter(ref_cols) != Counter(up_cols):
        return None
    pos = {tag: i for i, tag in enumerate(_tagged(up_cols))}
    return [pos[tag] for tag in _tagged(ref_cols)]


def _empty_slot_candidates(ref_cols: list[str], up_cols: list[str]) -> set[int]:
    """0-based reference positions that are blank in the upload while their header is elsewhere."""
    rc, uc = Counter(ref_cols), Counter(up_cols)
    out = set()
    for i, name in enumerate(ref_cols):
        if not name.strip() or rc[name] != 1 or uc.get(name, 0) != 1:
            continue
        if (i >= len(up_cols) or up_cols[i] == "") and up_cols.index(name) != i:
            out.add(i)
    return out


def _swap_into_empty_slots(ref_cols: list[str], up_cols: list[str], empty: set[int]) -> list[int] | None:
    """Move each misplaced column into its reference slot when that slot is a fully empty column.

    Returns layout[dest] = src (0-based) or None when nothing can be moved.
    """
    width = max(len(ref_cols), len(up_cols))
    cur = list(up_cols) + [""] * (width - len(up_cols))
    layout = list(range(width))
    empty = set(empty)
    rc = Counter(ref_cols)
    changed = True
    while changed:
        changed = False
        cc = Counter(cur)
        for i, name in enumerate(ref_cols):
            if not name.strip() or rc[name] != 1 or cc.get(name, 0) != 1:
                continue
            j = cur.index(name)
            if j == i or cur[i] != "" or i not in empty:
                continue
            cur[i], cur[j] = cur[j], cur[i]
            layout[i], layout[j] = layout[j], layout[i]
            empty.discard(i)
            empty.add(j)
            changed = True
            break
    return None if layout == list(range(width)) else layout


_CELL_RE = re.compile(rb"<c\b([^>]*?)(/>|>(.*?)</c>)", re.S)
_R_ATTR_RE = re.compile(rb'(\sr=")([A-Z]+)(\d+)(")')
_VALUE_RE = re.compile(rb"<v(?:\s[^>]*)?>[^<]")


def _cell_has_value(body: bytes | None) -> bool:
    if not body:
        return False
    return bool(_VALUE_RE.search(body)) or b"<is" in body or re.search(rb"<f[\s>/]", body) is not None


def _nonempty_columns(sheet_xml: bytes, cols: set[int]) -> set[int]:
    """Which of the given 1-based columns contain any value (header or data)."""
    letters = {get_column_letter(c).encode(): c for c in cols}
    found: set[int] = set()
    start = sheet_xml.find(b"<sheetData")
    end = sheet_xml.rfind(b"</sheetData>")
    if start < 0 or end < 0:
        return found
    for m in _CELL_RE.finditer(sheet_xml, start, end):
        r = _R_ATTR_RE.search(m.group(1))
        if r is None:
            return set(cols)  # cells without references: treat as non-empty (no move)
        col = letters.get(r.group(2))
        if col is None or col in found:
            continue
        if _cell_has_value(m.group(3)):
            found.add(col)
            if found == cols:
                break
    return found


def _describe_moves(up_cols: list[str], layout: list[int]) -> list[str]:
    moves = []
    for dest, src in enumerate(layout):
        if src == dest:
            continue
        name = up_cols[src] if src < len(up_cols) else ""
        if name.strip():
            moves.append(f"'{name}': {get_column_letter(src + 1)} → {get_column_letter(dest + 1)}")
    return moves


def plan_correction(raw: bytes, reference_tabs: list[dict], uploaded_tabs: list[dict] | None = None) -> dict:
    """Work out which tabs/columns can be put in place by moving only."""
    if uploaded_tabs is None:
        uploaded_tabs = read_structure(io.BytesIO(raw))
    pairs = _pair_tabs(reference_tabs, uploaded_tabs)
    sheet_order = _tab_order(pairs, len(uploaded_tabs))

    column_layouts: dict[str, list[int]] = {}
    column_moves: dict[str, list[str]] = {}
    needs_scan: dict[str, tuple[dict, dict, set[int]]] = {}

    for ref, idx in pairs:
        if idx is None:
            continue
        up = uploaded_tabs[idx]
        layout = _pure_permutation(ref["columns"], up["columns"])
        if layout is not None:
            column_layouts[up["name"]] = layout
            continue
        cand = _empty_slot_candidates(ref["columns"], up["columns"])
        if cand:
            needs_scan[up["name"]] = (ref, up, cand)

    if needs_scan:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            paths = dict(_sheet_paths(z))
            for name, (ref, up, cand) in needs_scan.items():
                cols1 = {i + 1 for i in cand}
                nonempty = _nonempty_columns(z.read(paths[name]), cols1)
                empty = {c - 1 for c in cols1 - nonempty}
                layout = _swap_into_empty_slots(ref["columns"], up["columns"], empty)
                if layout is not None:
                    column_layouts[name] = layout

    actions = []
    if sheet_order is not None:
        actions.append("Reorder tabs to: " + " → ".join(uploaded_tabs[i]["name"] for i in sheet_order))
    for name, layout in column_layouts.items():
        moves = _describe_moves(next(t for t in uploaded_tabs if t["name"] == name)["columns"], layout)
        column_moves[name] = moves
        actions.append(f"Move columns on '{name}': " + ", ".join(moves))

    simulated = apply_plan_to_structure(uploaded_tabs, sheet_order, column_layouts)
    remaining = compare(reference_tabs, simulated)["differences"]

    return {
        "can_correct": sheet_order is not None or bool(column_layouts),
        "sheet_order": sheet_order,
        "column_layouts": column_layouts,
        "column_moves": column_moves,
        "actions": actions,
        "remaining": remaining,
    }


def apply_plan_to_structure(uploaded_tabs, sheet_order, column_layouts) -> list[dict]:
    """The tab/column structure the file will have after correction."""
    out = []
    order = sheet_order if sheet_order is not None else range(len(uploaded_tabs))
    for i in order:
        t = dict(uploaded_tabs[i])
        layout = column_layouts.get(t["name"])
        if layout is not None:
            cols = list(t["columns"]) + [""] * (len(layout) - len(t["columns"]))
            new_cols = [cols[src] for src in layout]
            while new_cols and new_cols[-1].strip() == "":
                new_cols.pop()
            t["columns"] = new_cols
        out.append(t)
    return out


# --------------------------------------------------------------------------- zip / xml helpers


def _rels_path(part: str) -> str:
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def _resolve(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _workbook_part(z: zipfile.ZipFile) -> str:
    rels = z.read("_rels/.rels").decode("utf-8")
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        if re.search(r'Type="[^"]*/officeDocument"', tag):
            return _resolve("", re.search(r'Target="([^"]+)"', tag).group(1))
    return "xl/workbook.xml"


def _rel_prefix(workbook_xml: str) -> str:
    m = re.search(
        r'xmlns:(\w+)="http://schemas\.openxmlformats\.org/officeDocument/2006/relationships"',
        workbook_xml)
    return m.group(1) if m else "r"


_SHEET_EL_RE = re.compile(r"<sheet\b[^>]*?(?:/>|>.*?</sheet>)", re.S)


def _attr(tag: str, name: str) -> str | None:
    m = re.search(rf'\s{re.escape(name)}="([^"]*)"', tag)
    return m.group(1) if m else None


def _sheet_paths(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """[(sheet name, zip path of its worksheet xml)] in workbook order."""
    wb_part = _workbook_part(z)
    wb = z.read(wb_part).decode("utf-8")
    prefix = _rel_prefix(wb)
    rels = z.read(_rels_path(wb_part)).decode("utf-8")
    rid_target = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        rid_target[_attr(tag, "Id")] = _attr(tag, "Target")
    out = []
    for m in _SHEET_EL_RE.finditer(wb):
        tag = m.group(0)
        name = unescape(_attr(tag, "name"), _XML_ENTITIES)
        rid = _attr(tag, f"{prefix}:id")
        out.append((name, _resolve(wb_part, rid_target[rid])))
    return out


# --------------------------------------------------------------------------- column moves


_REF_RE = re.compile(r"^(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?$")


def _map_range(ref: str, col_map: dict[int, int], what: str) -> str:
    """Remap one A1 / A1:B2 reference for a column permutation, or raise if unsafe."""
    m = _REF_RE.match(ref)
    if not m:
        raise CorrectionError(f"Unrecognised cell reference '{ref}' in {what}.")
    c1 = column_index_from_string(m.group(2))
    c2 = column_index_from_string(m.group(6)) if m.group(6) else c1
    lo, hi = min(c1, c2), max(c1, c2)
    inside = [c for c in col_map if lo <= c <= hi]
    if not inside:
        return ref
    if lo == hi:
        new = get_column_letter(col_map[lo])
        a = f"{m.group(1)}{new}{m.group(3)}{m.group(4)}"
        if m.group(6) is None:
            return a
        return f"{a}:{m.group(5)}{new}{m.group(7)}{m.group(8)}"
    if all(lo <= col_map[c] <= hi for c in inside):
        return ref
    raise CorrectionError(f"{what} ({ref}) spans moved columns; cannot move them safely.")


def _map_ref_list(value: str, col_map, what: str) -> str:
    return " ".join(_map_range(p, col_map, what) for p in value.split())


_UNSAFE_PARTS = (b"<tableParts", b"<drawing", b"<legacyDrawing", b"<oleObjects", b"<controls")


@lru_cache(maxsize=None)
def _col_index(letter: bytes) -> int:
    return column_index_from_string(letter.decode())


def _rewrite_sheet_columns(xml: bytes, layout: list[int], sheet_name: str) -> bytes:
    col_map = {src + 1: dest + 1 for dest, src in enumerate(layout) if src != dest}
    if not col_map:
        return xml
    moved_letters = {get_column_letter(c).encode(): get_column_letter(n).encode()
                     for c, n in col_map.items()}

    sd_open = re.search(rb"<sheetData\b[^>]*?(/?)>", xml)
    if sd_open is None or sd_open.group(1) == b"/":
        return xml
    sd_close = xml.rfind(b"</sheetData>")
    head, body, tail = xml[:sd_open.end()], xml[sd_open.end():sd_close], xml[sd_close:]

    for marker in _UNSAFE_PARTS:
        if marker in head or marker in tail:
            raise CorrectionError(
                f"Tab '{sheet_name}' has tables, drawings, comments or controls; "
                "columns were not moved to avoid breaking them.")
    if re.search(rb"<f[\s>/]", body):
        raise CorrectionError(
            f"Tab '{sheet_name}' contains formulas; columns were not moved to avoid breaking them.")
    for tag in (b"conditionalFormatting", b"dataValidation"):
        for m in re.finditer(rb"<(?:\w+:)?" + tag + rb"\b[^>]*>", tail):
            sq = re.search(rb'sqref="([^"]*)"', m.group(0))
            ranges = sq.group(1).decode() if sq else ""
            for r in ranges.split():
                mm = _REF_RE.match(r)
                if not mm:
                    continue
                c1 = column_index_from_string(mm.group(2))
                c2 = column_index_from_string(mm.group(6)) if mm.group(6) else c1
                if any(min(c1, c2) <= c <= max(c1, c2) for c in col_map):
                    raise CorrectionError(
                        f"Tab '{sheet_name}' has conditional formatting / data validation on "
                        "moved columns; columns were not moved.")
        if re.search(rb"<xm:sqref>", tail) and tag in tail:
            raise CorrectionError(
                f"Tab '{sheet_name}' has extended conditional formatting / data validation; "
                "columns were not moved.")

    # Cells: change only the column letter in r="..", then keep cells sorted within the row.
    def fix_row(m: re.Match) -> bytes:
        row = m.group(0)
        if row.endswith(b"/>") and not row.endswith(b"</row>"):
            return row
        open_end = row.find(b">") + 1
        open_tag, inner, close = row[:open_end], row[open_end:-len(b"</row>")], b"</row>"
        cells = []
        pos = 0
        touched = False
        for cm in _CELL_RE.finditer(inner):
            if inner[pos:cm.start()].strip():
                raise CorrectionError(f"Unexpected content in a row of tab '{sheet_name}'.")
            pos = cm.end()
            cell = cm.group(0)
            r = _R_ATTR_RE.search(cm.group(1))
            if r is None:
                raise CorrectionError(f"A cell without a reference was found in tab '{sheet_name}'.")
            letter = r.group(2)
            new_letter = moved_letters.get(letter)
            if new_letter is not None:
                touched = True
                s, e = r.span(2)
                cell = cell[:2 + s] + new_letter + cell[2 + e:]
                letter = new_letter
            cells.append((_col_index(letter), cell))
        if inner[pos:].strip():
            raise CorrectionError(f"Unexpected content in a row of tab '{sheet_name}'.")
        if not touched:
            return row
        cells.sort(key=lambda t: t[0])
        spans = re.search(rb'\sspans="(\d+):(\d+)"', open_tag)
        if spans:
            lo, hi = int(spans.group(1)), int(spans.group(2))
            nlo, nhi = min(lo, cells[0][0]), max(hi, cells[-1][0])
            if (nlo, nhi) != (lo, hi):
                open_tag = (open_tag[:spans.start(1)] + str(nlo).encode() + b":" + str(nhi).encode()
                            + open_tag[spans.end(2):])
        return open_tag + b"".join(c for _, c in cells) + close

    body = re.sub(rb"<row\b[^>]*?(?:/>|>.*?</row>)", fix_row, body, flags=re.S)

    # <dimension ref>: bounding box of the used columns after the move.
    def fix_dimension(m: re.Match) -> bytes:
        ref = m.group(2).decode()
        mm = _REF_RE.match(ref)
        if not mm or not mm.group(6):
            return m.group(0)
        c1, c2 = column_index_from_string(mm.group(2)), column_index_from_string(mm.group(6))
        cols = {col_map.get(c, c) for c in range(c1, c2 + 1)}
        new = (f"{get_column_letter(min(cols))}{mm.group(4)}:"
               f"{get_column_letter(max(cols))}{mm.group(8)}")
        return m.group(1) + new.encode() + m.group(3)

    head = re.sub(rb'(<dimension\b[^>]*?\sref=")([^"]*)(")', fix_dimension, head)

    # <cols>: column widths/styles follow their column.
    def fix_cols(m: re.Match) -> bytes:
        out = []
        for cm in re.finditer(rb"<col\b[^>]*?/>", m.group(2)):
            tag = cm.group(0)
            mn = int(re.search(rb'\smin="(\d+)"', tag).group(1))
            mx = int(re.search(rb'\smax="(\d+)"', tag).group(1))
            inside = [c for c in col_map if mn <= c <= mx]
            if not inside or all(mn <= col_map[c] <= mx for c in inside):
                out.append((mn, tag))
                continue
            # Split into single-column entries for the moved area, keep the rest as ranges.
            seg_start = None
            for k in range(mn, mx + 1):
                if k in col_map:
                    if seg_start is not None:
                        out.append((seg_start, _set_min_max(tag, seg_start, k - 1)))
                        seg_start = None
                    n = col_map[k]
                    out.append((n, _set_min_max(tag, n, n)))
                elif seg_start is None:
                    seg_start = k
            if seg_start is not None:
                out.append((seg_start, _set_min_max(tag, seg_start, mx)))
        out.sort(key=lambda t: t[0])
        return m.group(1) + b"".join(t for _, t in out) + m.group(3)

    head = re.sub(rb"(<cols\b[^>]*>)(.*?)(</cols>)", fix_cols, head, flags=re.S)

    # Ranges after sheetData (merged cells, hyperlinks, autofilter, sort state, ignored errors...).
    def fix_attr(m: re.Match) -> bytes:
        value = m.group(2).decode()
        return m.group(1) + _map_ref_list(value, col_map, f"tab '{sheet_name}'").encode() + m.group(3)

    def fix_autofilter(m: re.Match) -> bytes:
        block = m.group(0)
        ref = re.search(rb'\sref="([^"]*)"', block)
        if ref and re.search(rb"<filterColumn\b", block):
            mm = _REF_RE.match(ref.group(1).decode())
            if not mm:
                raise CorrectionError(f"Unrecognised autofilter on tab '{sheet_name}'.")
            start = column_index_from_string(mm.group(2))

            def fix_col_id(cm: re.Match) -> bytes:
                old = start + int(cm.group(2))
                return cm.group(1) + str(col_map.get(old, old) - start).encode() + cm.group(3)

            block = re.sub(rb'(<filterColumn\b[^>]*?\scolId=")(\d+)(")', fix_col_id, block)
        return block

    tail = re.sub(rb"<autoFilter\b.*?(?:</autoFilter>|/>)", fix_autofilter, tail, flags=re.S)
    tail = re.sub(rb'(\s(?:ref|sqref)=")([^"]*)(")', fix_attr, tail)

    return head + body + tail


def _set_min_max(tag: bytes, mn: int, mx: int) -> bytes:
    tag = re.sub(rb'(\smin=")\d+(")', lambda m: m.group(1) + str(mn).encode() + m.group(2), tag)
    return re.sub(rb'(\smax=")\d+(")', lambda m: m.group(1) + str(mx).encode() + m.group(2), tag)


# --------------------------------------------------------------------------- workbook.xml


def _rewrite_workbook(wb_xml: bytes, names_in_order: list[str], new_order: list[int] | None,
                      column_moves: dict[str, dict[int, int]]) -> bytes:
    text = wb_xml.decode("utf-8")

    if new_order is not None:
        sheets = re.search(r"(<sheets\b[^>]*>)(.*?)(</sheets>)", text, re.S)
        els = [m.group(0) for m in _SHEET_EL_RE.finditer(sheets.group(2))]
        if "".join(els) != re.sub(r">\s+<", "><", sheets.group(2).strip()):
            raise CorrectionError("Unexpected content in the workbook sheet list.")
        if len(els) != len(new_order):
            raise CorrectionError("Sheet list does not match the workbook tabs.")
        new_sheets = sheets.group(1) + "".join(els[i] for i in new_order) + sheets.group(3)
        text = text[:sheets.start()] + new_sheets + text[sheets.end():]

        new_pos = {old: new for new, old in enumerate(new_order)}

        def remap_index(m: re.Match) -> str:
            return m.group(1) + str(new_pos.get(int(m.group(2)), int(m.group(2)))) + m.group(3)

        text = re.sub(r'(<definedName\b[^>]*?\slocalSheetId=")(\d+)(")', remap_index, text)
        text = re.sub(r'(<workbookView\b[^>]*?\sactiveTab=")(\d+)(")', remap_index, text)
        text = re.sub(r'(<workbookView\b[^>]*?\sfirstSheet=")(\d+)(")', remap_index, text)

    for sheet_name, col_map in column_moves.items():
        prefix = (r"(?:'" + re.escape(sheet_name.replace("'", "''")) + r"'|(?<![\w.'])"
                  + re.escape(sheet_name) + r")!")
        any_ref = re.compile(prefix)
        cell_ref = re.compile(r"(" + prefix + r")(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w:$])")
        what = f"a defined name that points at '{sheet_name}'"

        def fix_name(m: re.Match) -> str:
            plain = unescape(m.group(2), _XML_ENTITIES)
            if not any_ref.search(plain):
                return m.group(0)
            if len(any_ref.findall(plain)) != len(cell_ref.findall(plain)):
                raise CorrectionError(f"Unrecognised reference in {what}; nothing was changed.")
            new_plain = cell_ref.sub(lambda r: r.group(1) + _map_range(r.group(2), col_map, what), plain)
            if new_plain == plain:
                return m.group(0)
            return m.group(1) + escape(new_plain) + m.group(3)

        text = re.sub(r"(<definedName\b[^>]*>)(.*?)(</definedName>)", fix_name, text, flags=re.S)

    return text.encode("utf-8")


# --------------------------------------------------------------------------- entry point


def correct_workbook(source: Union[str, IO[bytes], bytes], reference_tabs: list[dict]) -> tuple[bytes, dict]:
    """Return (corrected xlsx bytes, plan). Raises CorrectionError if nothing can be moved."""
    if isinstance(source, (bytes, bytearray)):
        raw = bytes(source)
    elif hasattr(source, "read"):
        raw = source.read()
    else:
        with open(source, "rb") as fh:
            raw = fh.read()

    uploaded = read_structure(io.BytesIO(raw))
    plan = plan_correction(raw, reference_tabs, uploaded)
    if not plan["can_correct"]:
        raise CorrectionError("Nothing in this file can be fixed by moving tabs or columns.")

    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin:
        wb_part = _workbook_part(zin)
        sheet_paths = _sheet_paths(zin)
        names = [n for n, _ in sheet_paths]
        path_of = dict(sheet_paths)

        col_maps = {
            name: {src + 1: dest + 1 for dest, src in enumerate(layout) if src != dest}
            for name, layout in plan["column_layouts"].items()
        }
        moved_paths = {path_of[name]: name for name in col_maps}
        moved_name_tokens = [escape(n).encode() for n in col_maps]

        new_parts: dict[str, bytes] = {
            wb_part: _rewrite_workbook(zin.read(wb_part), names, plan["sheet_order"], col_maps)
        }
        for path, name in moved_paths.items():
            new_parts[path] = _rewrite_sheet_columns(zin.read(path), plan["column_layouts"][name], name)

        with zipfile.ZipFile(out_buf, "w") as zout:
            for info in zin.infolist():
                data = new_parts.get(info.filename)
                if data is None:
                    data = zin.read(info.filename)
                    if (moved_name_tokens and info.filename in path_of.values()
                            and re.search(rb"<f[\s>/]", data)
                            and any(tok in data for tok in moved_name_tokens)):
                        raise CorrectionError(
                            "Another tab has formulas that point at a tab whose columns would move; "
                            "nothing was changed.")
                new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                new_info.create_system = info.create_system
                zout.writestr(new_info, data)

    return out_buf.getvalue(), plan


def correction_summary(plan: dict) -> str:
    if not plan.get("actions"):
        return "Nothing to correct by moving."
    return "\n".join(f"- {a}" for a in plan["actions"])
