"""Bin Counter — cycle-count bins from an Inventory-by-Item-and-Bin upload."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Exact headers from INVENTORY ADJUSTMENT IMPORT sample (incl. NBSP before Item).
ADJUSTMENT_HEADERS = [
    "Received by Employee (Req)",
    "Department (Req)",
    "Memo (Req)",
    "Date (Req)",
    "\xa0Item (Req)",
    "Adjust Qty. By (Req)",
    "Est. Unit Cost",
    "bin",
    "Location (Req)",
    "Inv. Adjustment External ID",
]

REQUIRED_INVENTORY_COLUMNS = [
    "Item",
    "UPC Code",
    "Bin Number",
    "Quantity On Hand",
]

# Optional columns used when present.
OPTIONAL_INVENTORY_COLUMNS = ["Pick Zone", "Location", "Quantity Available"]

# Employees from the sample adjustment workbook Sheet2 (for convenience dropdown).
SAMPLE_EMPLOYEES = [
    "PM-002 Heath Martin",
    "PM-007 Emily K Marion",
    "PM-034 J.M. Parks",
    "pm-1016 Alyssa  B Hall",
    "PM-005 Bryson Webb",
    "shelby@metroshoewarehouse.com Shelby Stewart",
    "PM-001 Jason Parks",
    "Marquez Marquez Borjas",
    "PM-006 Zac Webb",
    "PM-052 Takako Shaw",
    "8361 Rhett Eden",
    "PM-011 Matthew B Thompson",
]

BIN_PATTERN = re.compile(r"^\d{2}-\d{3}-\d{2}-\d{2}$")


@dataclass
class LineCount:
    item: str
    upc: str
    expected: float
    counted: float = 0.0
    location: str = "FULFILLMENT CENTER"
    pick_zone: str = ""
    unexpected: bool = False

    @property
    def difference(self) -> float:
        return self.counted - self.expected

    @property
    def status(self) -> str:
        diff = self.difference
        if abs(diff) < 1e-9:
            return "OK"
        return "OVER" if diff > 0 else "SHORT"


@dataclass
class BinState:
    bin_number: str
    lines: dict[str, LineCount] = field(default_factory=dict)
    completed: bool = False

    def line_key(self, item: str, upc: str) -> str:
        return f"{_norm(upc)}||{_norm(item)}"

    def ensure_line(
        self,
        *,
        item: str,
        upc: str,
        expected: float = 0.0,
        location: str = "FULFILLMENT CENTER",
        pick_zone: str = "",
        unexpected: bool = False,
    ) -> LineCount:
        key = self.line_key(item, upc)
        if key not in self.lines:
            self.lines[key] = LineCount(
                item=str(item),
                upc=str(upc) if upc is not None else "",
                expected=float(expected or 0),
                location=location or "FULFILLMENT CENTER",
                pick_zone=pick_zone or "",
                unexpected=unexpected,
            )
        return self.lines[key]


def _norm(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text.replace(".", "", 1).isdigit():
        text = text[:-2]
    return text


def _as_number(value: Any) -> float:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def load_inventory(data: bytes) -> pd.DataFrame:
    """Load and validate an Inventory-by-Item-and-Bin workbook."""
    df = pd.read_excel(io.BytesIO(data), dtype=str)
    df.columns = [_norm(c) for c in df.columns]

    missing = [c for c in REQUIRED_INVENTORY_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            "Upload must be an Inventory-by-Item-and-Bin export. "
            f"Missing column(s): {', '.join(missing)}"
        )

    keep = [c for c in REQUIRED_INVENTORY_COLUMNS + OPTIONAL_INVENTORY_COLUMNS if c in df.columns]
    df = df[keep].copy()
    df["Item"] = df["Item"].map(_norm)
    df["UPC Code"] = df["UPC Code"].map(_norm)
    df["Bin Number"] = df["Bin Number"].map(_norm)
    df = df[df["Bin Number"] != ""].copy()

    if "Location" not in df.columns:
        df["Location"] = "FULFILLMENT CENTER"
    else:
        df["Location"] = df["Location"].map(_norm).replace("", "FULFILLMENT CENTER")

    if "Pick Zone" not in df.columns:
        df["Pick Zone"] = ""
    else:
        df["Pick Zone"] = df["Pick Zone"].map(_norm)

    df["Quantity On Hand"] = df["Quantity On Hand"].map(_as_number)
    if "Quantity Available" in df.columns:
        df["Quantity Available"] = df["Quantity Available"].map(_as_number)

    if df.empty:
        raise ValueError("The uploaded inventory file has no bin rows.")
    return df


def unique_bins(df: pd.DataFrame) -> list[str]:
    return sorted(df["Bin Number"].unique().tolist())


def init_bin_states(df: pd.DataFrame) -> dict[str, BinState]:
    states: dict[str, BinState] = {}
    for bin_number, group in df.groupby("Bin Number", sort=True):
        state = BinState(bin_number=str(bin_number))
        for _, row in group.iterrows():
            state.ensure_line(
                item=row["Item"],
                upc=row["UPC Code"],
                expected=_as_number(row["Quantity On Hand"]),
                location=_norm(row.get("Location")) or "FULFILLMENT CENTER",
                pick_zone=_norm(row.get("Pick Zone")),
                unexpected=False,
            )
        states[str(bin_number)] = state
    return states


def find_bin(states: dict[str, BinState], scanned: str) -> BinState | None:
    key = _norm(scanned)
    if not key:
        return None
    if key in states:
        return states[key]
    # Case-insensitive / soft match
    lower = {b.lower(): b for b in states}
    if key.lower() in lower:
        return states[lower[key.lower()]]
    return None


def looks_like_bin(scanned: str, known_bins: set[str] | None = None) -> bool:
    text = _norm(scanned)
    if not text:
        return False
    if known_bins and text in known_bins:
        return True
    return bool(BIN_PATTERN.match(text))


def apply_item_scan(bin_state: BinState, scanned: str) -> tuple[LineCount | None, str]:
    """Increment counted qty for a UPC/Item scan in the current bin."""
    code = _norm(scanned)
    if not code:
        return None, "Scan a UPC or Item #."

    matches = [
        line
        for line in bin_state.lines.values()
        if not line.unexpected and (_norm(line.upc) == code or _norm(line.item) == code)
    ]
    if matches:
        line = matches[0]
        line.counted += 1
        return line, f"Counted {_norm(line.item) or _norm(line.upc)} → {line.counted:g} (expected {line.expected:g})"

    # Unexpected item in this bin — treat as overage starting at 1.
    line = bin_state.ensure_line(
        item=code,
        upc=code,
        expected=0.0,
        location=next(iter(bin_state.lines.values())).location if bin_state.lines else "FULFILLMENT CENTER",
        unexpected=True,
    )
    line.counted += 1
    return line, f"Unexpected item {code} in bin {bin_state.bin_number} → counted {line.counted:g} (OVER)"


def set_counted(bin_state: BinState, key: str, qty: float) -> None:
    if key in bin_state.lines:
        bin_state.lines[key].counted = max(0.0, float(qty))


def bin_progress(states: dict[str, BinState]) -> dict[str, Any]:
    total = len(states)
    completed = sum(1 for s in states.values() if s.completed)
    touched = sum(
        1
        for s in states.values()
        if s.completed or any(line.counted > 0 for line in s.lines.values())
    )
    return {
        "total_bins": total,
        "completed_bins": completed,
        "touched_bins": touched,
        "all_complete": total > 0 and completed == total,
    }


def iter_difference_rows(states: dict[str, BinState], *, variances_only: bool = False):
    for bin_number in sorted(states):
        state = states[bin_number]
        for line in sorted(state.lines.values(), key=lambda L: (_norm(L.item), _norm(L.upc))):
            if variances_only and abs(line.difference) < 1e-9:
                continue
            yield {
                "Bin Number": bin_number,
                "Item": line.item,
                "UPC Code": line.upc,
                "Expected Qty": line.expected,
                "Counted Qty": line.counted,
                "Difference": line.difference,
                "Status": line.status,
                "Location": line.location or "FULFILLMENT CENTER",
                "Pick Zone": line.pick_zone or "",
                "Unexpected Item": "Yes" if line.unexpected else "No",
                "Bin Completed": "Yes" if state.completed else "No",
            }


def iter_adjustment_rows(
    states: dict[str, BinState],
    *,
    employee: str,
    department: str,
    memo: str,
    adj_date: date | datetime,
    location_override: str | None,
    external_id: str,
    adjustment_account: str = "",
):
    """Yield NetSuite-style inventory adjustment import rows for non-zero diffs."""
    for row in iter_difference_rows(states, variances_only=True):
        loc = location_override or row["Location"] or "FULFILLMENT CENTER"
        payload = {
            "Received by Employee (Req)": employee,
            "Department (Req)": department,
            "Memo (Req)": memo,
            "Date (Req)": adj_date,
            "\xa0Item (Req)": row["Item"],
            "Adjust Qty. By (Req)": row["Difference"],
            "Est. Unit Cost": None,
            "bin": row["Bin Number"],
            "Location (Req)": loc,
            "Inv. Adjustment External ID": external_id or memo,
        }
        # Optional account column kept for UI/config; only written if provided
        # via a separate helper when building extended exports. Stored on row
        # metadata through department/location matching the sample import.
        payload["_adjustment_account"] = adjustment_account
        yield payload


def build_report(
    states: dict[str, BinState],
    *,
    employee: str,
    department: str,
    memo: str,
    adj_date: date | datetime,
    location_override: str | None,
    external_id: str,
    adjustment_account: str = "",
) -> bytes:
    wb = Workbook()

    # --- Differences ---
    ws_diff = wb.active
    ws_diff.title = "Differences"
    diff_headers = [
        "Bin Number",
        "Item",
        "UPC Code",
        "Expected Qty",
        "Counted Qty",
        "Difference",
        "Status",
        "Location",
        "Pick Zone",
        "Unexpected Item",
        "Bin Completed",
    ]
    ws_diff.append(diff_headers)

    header_font = Font(bold=True)
    over_fill = PatternFill("solid", fgColor="C6EFCE")
    short_fill = PatternFill("solid", fgColor="FFC7CE")
    ok_fill = PatternFill("solid", fgColor="FFEB9C")
    thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for cell in ws_diff[1]:
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    variance_rows = 0
    for row in iter_difference_rows(states, variances_only=False):
        values = [row[h] for h in diff_headers]
        ws_diff.append(values)
        excel_row = ws_diff.max_row
        fill = None
        if row["Status"] == "OVER":
            fill = over_fill
            variance_rows += 1
        elif row["Status"] == "SHORT":
            fill = short_fill
            variance_rows += 1
        elif abs(row["Difference"]) < 1e-9 and row["Bin Completed"]:
            fill = ok_fill
        for col in range(1, len(diff_headers) + 1):
            cell = ws_diff.cell(excel_row, col)
            cell.border = thin
            if fill and row["Status"] in ("OVER", "SHORT"):
                cell.fill = fill

    # Variances-only helper sheet for quick review
    ws_var = wb.create_sheet("Variances Only")
    ws_var.append(diff_headers)
    for cell in ws_var[1]:
        cell.font = header_font
    for row in iter_difference_rows(states, variances_only=True):
        ws_var.append([row[h] for h in diff_headers])
        excel_row = ws_var.max_row
        fill = over_fill if row["Status"] == "OVER" else short_fill
        for col in range(1, len(diff_headers) + 1):
            ws_var.cell(excel_row, col).fill = fill

    # --- Adjustment (import format + account #) ---
    # Sample import columns, with Adjustment Account # inserted after Department.
    ws_adj = wb.create_sheet("Adjustment")
    headers = (
        list(ADJUSTMENT_HEADERS[:2])
        + ["Adjustment Account #"]
        + list(ADJUSTMENT_HEADERS[2:])
    )

    ws_adj.append(headers)
    for cell in ws_adj[1]:
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    for payload in iter_adjustment_rows(
        states,
        employee=employee,
        department=department,
        memo=memo,
        adj_date=adj_date,
        location_override=location_override,
        external_id=external_id,
        adjustment_account=adjustment_account,
    ):
        row_out = []
        for h in headers:
            if h == "Adjustment Account #":
                row_out.append(adjustment_account or "")
            else:
                row_out.append(payload.get(h))
        ws_adj.append(row_out)
        date_col = headers.index("Date (Req)") + 1
        cell = ws_adj.cell(ws_adj.max_row, date_col)
        if isinstance(adj_date, (date, datetime)):
            cell.number_format = "M/D/YYYY"

    # Import-ready sheet matching the sample file headers exactly (no extra columns).
    ws_import = wb.create_sheet("Adjustment Import")
    ws_import.append(list(ADJUSTMENT_HEADERS))
    for cell in ws_import[1]:
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for payload in iter_adjustment_rows(
        states,
        employee=employee,
        department=department,
        memo=memo,
        adj_date=adj_date,
        location_override=location_override,
        external_id=external_id,
        adjustment_account=adjustment_account,
    ):
        ws_import.append([payload.get(h) for h in ADJUSTMENT_HEADERS])
        date_col = ADJUSTMENT_HEADERS.index("Date (Req)") + 1
        cell = ws_import.cell(ws_import.max_row, date_col)
        if isinstance(adj_date, (date, datetime)):
            cell.number_format = "M/D/YYYY"

    # Summary
    ws_sum = wb.create_sheet("Summary", 0)
    progress = bin_progress(states)
    over_qty = sum(max(r["Difference"], 0) for r in iter_difference_rows(states, variances_only=True))
    short_qty = sum(min(r["Difference"], 0) for r in iter_difference_rows(states, variances_only=True))
    summary_lines = [
        ("Report", "Bin Counter"),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total bins", progress["total_bins"]),
        ("Bins completed", progress["completed_bins"]),
        ("Bins with activity", progress["touched_bins"]),
        ("All bins complete", "Yes" if progress["all_complete"] else "No"),
        ("Variance lines", variance_rows),
        ("Total overage qty", over_qty),
        ("Total shortage qty", short_qty),
        ("Adjustment account #", adjustment_account or "(not set)"),
        ("Department", department),
        ("Location", location_override or "(from bin rows)"),
        ("Memo", memo),
        ("Received by", employee),
    ]
    ws_sum.append(["Field", "Value"])
    ws_sum["A1"].font = header_font
    ws_sum["B1"].font = header_font
    for field_name, value in summary_lines:
        ws_sum.append([field_name, value])

    for ws in (ws_sum, ws_diff, ws_var, ws_adj, ws_import):
        _autosize(ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _autosize(ws) -> None:
    for idx, col in enumerate(ws.columns, start=1):
        width = 12
        for cell in col[:200]:
            if cell.value is not None:
                width = max(width, min(len(str(cell.value)) + 2, 42))
        ws.column_dimensions[get_column_letter(idx)].width = width
