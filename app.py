import io
from collections import Counter
from datetime import date, datetime

import pandas as pd
import streamlit as st

from bin_counter import (
    SAMPLE_EMPLOYEES,
    apply_item_scan,
    bin_progress,
    build_report,
    find_bin,
    init_bin_states,
    load_inventory,
    looks_like_bin,
    set_counted,
    unique_bins,
)
from bin_counter_access import (
    DISPLAY_NAMES,
    can_access_bin_counter,
    verify_bin_counter_login,
)
from correct_workbook import CorrectionError, correct_workbook, correction_summary, plan_correction
from schema_compare import compare, load_reference, read_structure

st.set_page_config(page_title="FBA INV Tools", page_icon="📊", layout="wide")


@st.cache_data(show_spinner=False, max_entries=5)
def structure_from_bytes(data: bytes) -> list[dict]:
    return read_structure(io.BytesIO(data))


@st.cache_data(show_spinner=False, max_entries=5)
def correction_plan_for(data: bytes, ref_tabs: list[dict], up_tabs: list[dict]) -> dict:
    return plan_correction(data, ref_tabs, up_tabs)


@st.cache_data(show_spinner=False, max_entries=3)
def corrected_bytes(data: bytes, ref_tabs: list[dict]) -> bytes:
    out, _ = correct_workbook(data, ref_tabs)
    return out


def _reset_bin_counter_state() -> None:
    for key in list(st.session_state.keys()):
        if key.startswith("bc_"):
            st.session_state.pop(key, None)


def render_report_checker() -> None:
    reference = load_reference()
    ref_tabs = reference["tabs"]

    st.title("📊 FBA INV Report — Tab & Column Checker")
    st.caption(
        f"Reference (source of truth): **{reference['source_file']}** — {len(ref_tabs)} tabs. "
        "Dates in the file name and tab names (e.g. `11.9.26`, `11.1-11.7.26`) are ignored. "
        "Columns are read from row 1 of each tab and compared by name and position."
    )

    with st.sidebar:
        st.header("Reference structure")
        for t in ref_tabs:
            with st.expander(f"{t['key']}  ·  {len(t['columns'])} columns"):
                st.caption(f"Reference tab name: {t['name']}")
                if t["columns"]:
                    st.dataframe(
                        pd.DataFrame(
                            {"Column name": [c if c.strip() else "(blank)" for c in t["columns"]]},
                            index=range(1, len(t["columns"]) + 1),
                        ),
                        width="stretch",
                    )
                else:
                    st.write("No columns (tab has no header row).")

    uploaded = st.file_uploader("Upload an FBA INV REPORTS workbook to check", type=["xlsx", "xlsm"])

    if uploaded is None:
        st.info("Upload a file to compare it against the reference.")
        return

    file_bytes = uploaded.getvalue()

    # Drop a previous corrected download if the uploaded file changed.
    _file_id = f"{uploaded.name}:{len(file_bytes)}"
    if st.session_state.get("corrected_source_id") != _file_id:
        st.session_state.pop("corrected_file", None)
        st.session_state.pop("corrected_name", None)
        st.session_state.pop("corrected_actions", None)
        st.session_state["corrected_source_id"] = _file_id

    with st.spinner(f"Reading tabs and columns from {uploaded.name} ..."):
        try:
            up_tabs = structure_from_bytes(file_bytes)
        except Exception as exc:
            st.error(f"Could not read **{uploaded.name}** as an Excel workbook: {exc}")
            return

    result = compare(ref_tabs, up_tabs)
    diffs = result["differences"]
    tabs = result["tabs"]

    st.subheader(f"Results for: {uploaded.name}")

    if not diffs:
        st.success(
            f"✅ CLEARED — No differences. All {len(ref_tabs)} tabs and their columns match the reference."
        )
    else:
        tabs_with_diffs = [t for t in tabs if t.differences]
        st.error(
            f"❌ {len(diffs)} difference{'s' if len(diffs) != 1 else ''} found "
            f"in {len(tabs_with_diffs)} tab{'s' if len(tabs_with_diffs) != 1 else ''}."
        )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total differences", len(diffs))
    c2.metric("Tabs with differences", sum(1 for t in tabs if t.differences))
    c3.metric("Tabs matching", sum(1 for t in tabs if t.status == "Match"))
    c4.metric("Tabs in uploaded file", len(up_tabs))

    summary = pd.DataFrame([
        {
            "Tab (date ignored)": (t.differences[0].tab if t.differences else
                                   next(r["key"] for r in ref_tabs if r["name"] == t.reference_name)),
            "Reference tab name": t.reference_name or "— (not in reference)",
            "Uploaded tab name": t.uploaded_name or "— (not in upload)",
            "Status": ("✅ Match" if t.status == "Match" else f"❌ {t.status}"),
            "Differences": len(t.differences),
        }
        for t in tabs
    ])

    def _row_style(row):
        color = "" if row["Differences"] == 0 else "background-color: rgba(255, 75, 75, 0.18)"
        return [color] * len(row)

    st.markdown("### Summary by tab")
    st.dataframe(summary.style.apply(_row_style, axis=1), width="stretch", hide_index=True)

    if diffs:
        st.markdown("### Differences by type")
        by_kind = Counter(d.kind for d in diffs)
        st.dataframe(
            pd.DataFrame(by_kind.most_common(), columns=["Difference type", "Count"]),
            hide_index=True,
        )

        st.markdown("### All differences")
        diff_df = pd.DataFrame([
            {
                "#": i,
                "Tab": d.tab,
                "Type": d.kind,
                "Location": d.location,
                "Expected (reference)": d.expected,
                "Found (uploaded)": d.found,
                "Details": d.detail,
            }
            for i, d in enumerate(diffs, start=1)
        ])
        st.dataframe(diff_df, width="stretch", hide_index=True)
        st.download_button(
            "Download differences (CSV)",
            diff_df.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"differences_{uploaded.name.rsplit('.', 1)[0]}.csv",
            mime="text/csv",
        )

        st.markdown("### Correct misaligned tabs / columns")
        with st.spinner("Checking which tabs/columns can be moved into place ..."):
            plan = correction_plan_for(file_bytes, ref_tabs, up_tabs)
        remaining_after = plan["remaining"]

        def _diff_lines(items):
            return "\n".join(f"- **{d.tab}** — {d.kind}: {d.detail}" for d in items)

        if plan["can_correct"]:
            st.info(
                "Misaligned tabs/columns can be **moved** into the reference positions. "
                "Only positions change — cell values and formatting are left exactly as they are."
            )
            st.markdown("**What will be moved:**\n" + correction_summary(plan))
            if remaining_after:
                st.warning(
                    f"After moving, **{len(remaining_after)} difference(s) will still remain**. "
                    "These cannot be fixed by moving (the column/tab is missing, extra, or renamed — "
                    "for example a column that was pasted over). Fix them in the source report:\n\n"
                    + _diff_lines(remaining_after)
                )
            else:
                st.success("After moving, the file will fully match the reference.")

            stem, _, ext = uploaded.name.rpartition(".")
            out_name = f"{stem or uploaded.name}_corrected.{ext or 'xlsx'}"

            if st.button("Build corrected file", type="primary"):
                with st.spinner("Moving misaligned tabs/columns (data and formatting unchanged) ..."):
                    try:
                        st.session_state["corrected_file"] = corrected_bytes(file_bytes, ref_tabs)
                        st.session_state["corrected_name"] = out_name
                        st.session_state["corrected_source_id"] = _file_id
                    except CorrectionError as exc:
                        st.session_state.pop("corrected_file", None)
                        st.error(f"Nothing was changed: {exc}")
                    except Exception as exc:
                        st.session_state.pop("corrected_file", None)
                        st.error(f"Could not build corrected file: {exc}")

            if st.session_state.get("corrected_file"):
                fixed = st.session_state["corrected_file"]
                fixed_name = st.session_state.get("corrected_name", out_name)
                with st.spinner("Verifying the corrected file ..."):
                    after = compare(ref_tabs, structure_from_bytes(fixed))["differences"]
                if not after:
                    st.success("✅ Corrected file verified — CLEARED, it matches the reference tabs and columns.")
                else:
                    st.warning(
                        f"Corrected file verified — all movable items are in place. "
                        f"{len(after)} difference(s) remain that moving cannot fix:\n\n" + _diff_lines(after)
                    )
                st.download_button(
                    "Download corrected Excel file",
                    data=fixed,
                    file_name=fixed_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        else:
            st.caption(
                "Nothing here can be fixed by moving tabs or columns. "
                "Missing, extra, renamed, or pasted-over columns must be fixed in the source report."
            )

    st.markdown("### Column detail per tab")

    def _mismatch_style(row):
        color = "" if row["Same?"] == "✅" else "background-color: rgba(255, 75, 75, 0.18)"
        return [color] * len(row)

    for t in tabs:
        title = t.uploaded_name or t.reference_name
        icon = "✅" if not t.differences else "❌"
        label = f"{icon} {title} — {len(t.differences)} difference{'s' if len(t.differences) != 1 else ''}"
        with st.expander(label, expanded=bool(t.differences)):
            if t.differences:
                for d in t.differences:
                    st.markdown(f"- **{d.kind}** — {d.detail}")
            else:
                st.markdown("No differences in this tab.")
            if t.column_rows:
                st.dataframe(
                    pd.DataFrame(t.column_rows).style.apply(_mismatch_style, axis=1),
                    width="stretch",
                    hide_index=True,
                )
            elif t.status != "Missing tab":
                st.caption("Neither the reference nor the uploaded tab has any column headers.")


def _lines_dataframe(bin_state) -> pd.DataFrame:
    rows = []
    for key, line in sorted(bin_state.lines.items(), key=lambda kv: (kv[1].item, kv[1].upc)):
        rows.append(
            {
                "_key": key,
                "Item": line.item,
                "UPC Code": line.upc,
                "Expected": line.expected,
                "Counted": line.counted,
                "Difference": line.difference,
                "Status": line.status,
                "Unexpected": "Yes" if line.unexpected else "",
            }
        )
    return pd.DataFrame(rows)


def render_bin_counter() -> None:
    st.title("📦 Bin Counter")
    st.caption(
        "Upload an **Inventory by Item and Bin** export, scan each **Bin #**, then scan "
        "**UPC / Item #** to count. Overages and shortages update live. When counting is done, "
        "download a report with differences and an **Adjustment** tab in NetSuite import format."
    )

    uploaded = st.file_uploader(
        "1) Upload Inventory by Item and Bin file",
        type=["xlsx", "xlsm"],
        key="bc_upload",
        help="Example columns: Item, UPC Code, Bin Number, Pick Zone, Location, Quantity On Hand, Quantity Available",
    )

    if uploaded is None:
        st.info("Upload an Inventory-by-Item-and-Bin workbook to begin counting.")
        with st.expander("Expected upload / download format"):
            st.markdown(
                "- Upload: **Item**, **UPC Code**, **Bin Number**, **Quantity On Hand** (required); "
                "**Pick Zone**, **Location**, **Quantity Available** (optional)\n"
                "- Download tabs: **Summary**, **Differences**, **Variances Only**, "
                "**Adjustment** (with Adjustment Account #), and **Adjustment Import** "
                "(exact NetSuite sample columns)"
            )
        return

    file_bytes = uploaded.getvalue()
    file_id = f"{uploaded.name}:{len(file_bytes)}"
    if st.session_state.get("bc_source_id") != file_id:
        try:
            inventory = load_inventory(file_bytes)
        except Exception as exc:
            st.error(f"Could not read inventory file: {exc}")
            return
        st.session_state["bc_source_id"] = file_id
        st.session_state["bc_inventory"] = inventory
        st.session_state["bc_states"] = init_bin_states(inventory)
        st.session_state["bc_current_bin"] = None
        st.session_state["bc_last_msg"] = ""
        st.session_state["bc_upload_name"] = uploaded.name

    inventory: pd.DataFrame = st.session_state["bc_inventory"]
    states = st.session_state["bc_states"]
    bins = unique_bins(inventory)
    progress = bin_progress(states)

    # --- Adjustment header defaults (used on download) ---
    with st.expander("Adjustment import defaults (used on download)", expanded=False):
        c1, c2, c3 = st.columns(3)
        with c1:
            employee = st.selectbox(
                "Received by Employee (Req)",
                options=[""] + SAMPLE_EMPLOYEES,
                index=(SAMPLE_EMPLOYEES.index("PM-011 Matthew B Thompson") + 1)
                if "PM-011 Matthew B Thompson" in SAMPLE_EMPLOYEES
                else 0,
                key="bc_employee",
            )
            if not employee:
                employee = st.text_input("Or type employee name", key="bc_employee_custom")
        with c2:
            department = st.text_input("Department (Req)", value="Admin", key="bc_department")
            adjustment_account = st.text_input(
                "Adjustment Account #",
                value="",
                key="bc_adj_account",
                help="Written on the Adjustment tab. Adjustment Import tab stays sample-format for NetSuite.",
            )
        with c3:
            location_default = st.text_input(
                "Location (Req)",
                value="FULFILLMENT CENTER",
                key="bc_location",
                help="Applied to adjustment rows. Leave as FULFILLMENT CENTER to match the sample import.",
            )
            adj_date = st.date_input("Date (Req)", value=date.today(), key="bc_date")

        memo = st.text_input(
            "Memo (Req)",
            value=f"bin count {date.today().strftime('%m.%d.%y')}",
            key="bc_memo",
        )
        external_id = st.text_input(
            "Inv. Adjustment External ID",
            value=memo,
            key="bc_external_id",
            help="Defaults to the same value as Memo.",
        )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Bins in upload", progress["total_bins"])
    m2.metric("Bins completed", f"{progress['completed_bins']} / {progress['total_bins']}")
    m3.metric("Bins with scans", progress["touched_bins"])
    m4.metric("Inventory lines", len(inventory))

    if progress["all_complete"]:
        st.success("All uploaded bins have been marked complete. Download the report below.")
    else:
        remaining = progress["total_bins"] - progress["completed_bins"]
        st.info(f"{remaining} bin(s) still need to be marked complete.")

    st.markdown("### Count bins")
    left, right = st.columns([1, 1])

    with left:
        st.markdown("**Bin #**")
        with st.form("bc_bin_form", clear_on_submit=True):
            bin_scan = st.text_input(
                "Scan / enter Bin #",
                placeholder="e.g. 02-000-01-01",
                label_visibility="collapsed",
                key="bc_bin_input",
            )
            bin_submitted = st.form_submit_button("Pull up bin", type="primary", width="stretch")

        if bin_submitted:
            scanned = (bin_scan or "").strip()
            match = find_bin(states, scanned)
            if match is None:
                st.session_state["bc_last_msg"] = f"Bin `{scanned}` was not found in the upload."
                st.session_state["bc_current_bin"] = None
            else:
                st.session_state["bc_current_bin"] = match.bin_number
                st.session_state["bc_last_msg"] = (
                    f"Loaded bin **{match.bin_number}** — {len(match.lines)} expected line(s)."
                )

        current_bin_id = st.session_state.get("bc_current_bin")
        if current_bin_id:
            # Quick jump list
            idx = bins.index(current_bin_id) if current_bin_id in bins else 0
            picked = st.selectbox(
                "Or choose bin",
                options=bins,
                index=idx,
                key="bc_bin_select",
            )
            if picked != current_bin_id:
                st.session_state["bc_current_bin"] = picked
                current_bin_id = picked
                st.session_state["bc_last_msg"] = f"Loaded bin **{picked}**."

    current_bin_id = st.session_state.get("bc_current_bin")
    current = states.get(current_bin_id) if current_bin_id else None

    with right:
        st.markdown("**UPC / Item #**")
        disabled = current is None
        with st.form("bc_item_form", clear_on_submit=True):
            item_scan = st.text_input(
                "Scan / enter UPC or Item #",
                placeholder="Scan barcode or item",
                label_visibility="collapsed",
                key="bc_item_input",
                disabled=disabled,
            )
            item_submitted = st.form_submit_button(
                "Count item",
                type="primary",
                width="stretch",
                disabled=disabled,
            )

        if disabled:
            st.caption("Pull up a Bin # first.")
        elif item_submitted:
            code = (item_scan or "").strip()
            # If they accidentally scan another bin into the item box, switch bins.
            if looks_like_bin(code, set(bins)) and find_bin(states, code):
                nxt = find_bin(states, code)
                st.session_state["bc_current_bin"] = nxt.bin_number
                st.session_state["bc_last_msg"] = (
                    f"Switched to bin **{nxt.bin_number}** (bin barcode scanned in item field)."
                )
                current = nxt
                current_bin_id = nxt.bin_number
            else:
                _line, msg = apply_item_scan(current, code)
                st.session_state["bc_last_msg"] = msg

    if st.session_state.get("bc_last_msg"):
        st.write(st.session_state["bc_last_msg"])

    if current is None:
        st.warning("Scan a Bin # to pull up the bin being counted.")
        _render_bin_status_table(states)
        _render_download_section(
            states,
            employee=employee,
            department=department,
            memo=memo,
            adj_date=adj_date,
            location_default=location_default,
            external_id=external_id,
            adjustment_account=adjustment_account,
            upload_name=st.session_state.get("bc_upload_name", "bin_count"),
            progress=progress,
        )
        return

    st.markdown(f"#### Current bin: `{current.bin_number}`")
    if current.completed:
        st.caption("This bin is marked complete. You can still adjust counts if needed.")

    df_lines = _lines_dataframe(current)
    overs = int((df_lines["Status"] == "OVER").sum()) if not df_lines.empty else 0
    shorts = int((df_lines["Status"] == "SHORT").sum()) if not df_lines.empty else 0
    oks = int((df_lines["Status"] == "OK").sum()) if not df_lines.empty else 0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Lines", len(df_lines))
    k2.metric("Overages", overs)
    k3.metric("Shortages", shorts)
    k4.metric("Matched", oks)

    display = df_lines.drop(columns=["_key"]) if not df_lines.empty else df_lines

    def _status_style(row):
        if row["Status"] == "OVER":
            color = "background-color: rgba(40, 167, 69, 0.18)"
        elif row["Status"] == "SHORT":
            color = "background-color: rgba(220, 53, 69, 0.18)"
        else:
            color = "background-color: rgba(255, 193, 7, 0.15)"
        return [color] * len(row)

    if not display.empty:
        st.dataframe(
            display.style.apply(_status_style, axis=1),
            width="stretch",
            hide_index=True,
            height=min(420, 40 + 35 * len(display)),
        )
    else:
        st.write("No lines in this bin.")

    with st.expander("Manual count adjustment"):
        if df_lines.empty:
            st.caption("Nothing to edit.")
        else:
            edit_labels = {
                row["_key"]: f"{row['Item']} | UPC {row['UPC Code']} (exp {row['Expected']:g})"
                for _, row in df_lines.iterrows()
            }
            chosen = st.selectbox(
                "Line",
                options=list(edit_labels.keys()),
                format_func=lambda k: edit_labels[k],
                key=f"bc_edit_line_{current.bin_number}",
            )
            current_qty = current.lines[chosen].counted
            new_qty = st.number_input(
                "Counted qty",
                min_value=0.0,
                step=1.0,
                value=float(current_qty),
                key=f"bc_edit_qty_{current.bin_number}_{chosen}",
            )
            if st.button("Apply counted qty", key=f"bc_apply_qty_{current.bin_number}"):
                set_counted(current, chosen, new_qty)
                st.session_state["bc_last_msg"] = f"Set counted qty to {new_qty:g}."
                st.rerun()

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("Mark bin complete", type="primary", width="stretch"):
            current.completed = True
            st.session_state["bc_last_msg"] = f"Bin **{current.bin_number}** marked complete."
            # Auto-advance to next incomplete bin
            next_bin = next((b for b in bins if not states[b].completed), None)
            if next_bin and next_bin != current.bin_number:
                st.session_state["bc_current_bin"] = next_bin
                st.session_state["bc_last_msg"] += f" Next: **{next_bin}**."
            st.rerun()
    with b2:
        if st.button("Reopen bin", width="stretch", disabled=not current.completed):
            current.completed = False
            st.session_state["bc_last_msg"] = f"Bin **{current.bin_number}** reopened."
            st.rerun()
    with b3:
        if st.button("Reset counts on this bin", width="stretch"):
            for line in current.lines.values():
                if line.unexpected:
                    continue
                line.counted = 0.0
            # Drop unexpected lines
            current.lines = {k: v for k, v in current.lines.items() if not v.unexpected}
            current.completed = False
            st.session_state["bc_last_msg"] = f"Counts reset for bin **{current.bin_number}**."
            st.rerun()

    _render_bin_status_table(states)
    _render_download_section(
        states,
        employee=employee,
        department=department,
        memo=memo,
        adj_date=adj_date,
        location_default=location_default,
        external_id=external_id,
        adjustment_account=adjustment_account,
        upload_name=st.session_state.get("bc_upload_name", "bin_count"),
        progress=bin_progress(states),
    )


def _render_bin_status_table(states) -> None:
    st.markdown("### Bin progress")
    rows = []
    for bin_number, state in states.items():
        overs = sum(1 for L in state.lines.values() if L.status == "OVER")
        shorts = sum(1 for L in state.lines.values() if L.status == "SHORT")
        counted_units = sum(L.counted for L in state.lines.values())
        expected_units = sum(L.expected for L in state.lines.values() if not L.unexpected)
        rows.append(
            {
                "Bin #": bin_number,
                "Status": "Complete" if state.completed else ("In progress" if counted_units else "Not started"),
                "Expected units": expected_units,
                "Counted units": counted_units,
                "Over lines": overs,
                "Short lines": shorts,
            }
        )
    st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True, height=260)


def _render_download_section(
    states,
    *,
    employee: str,
    department: str,
    memo: str,
    adj_date,
    location_default: str,
    external_id: str,
    adjustment_account: str,
    upload_name: str,
    progress: dict,
) -> None:
    st.markdown("### 2) Download report")
    if not employee or not department or not memo or not location_default:
        st.warning("Fill in Employee, Department, Memo, and Location under Adjustment import defaults before downloading.")
        return

    if not progress["all_complete"]:
        st.caption(
            "Not all bins are marked complete yet. You can still download a partial report; "
            "uncounted expected items will show as shortages."
        )

    stem = upload_name.rsplit(".", 1)[0]
    out_name = f"{stem}_bin_counter_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    report_bytes = build_report(
        states,
        employee=employee,
        department=department,
        memo=memo,
        adj_date=adj_date,
        location_override=location_default,
        external_id=external_id or memo,
        adjustment_account=adjustment_account,
    )

    st.download_button(
        "Download Bin Counter report (Differences + Adjustment)",
        data=report_bytes,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    if st.button("Start over (clear counts)"):
        _reset_bin_counter_state()
        st.rerun()


# ---------------------------------------------------------------------------
# App shell — tool picker keeps features isolated
# Bin Counter is visible only to: superadmin, Stephanie, Sunshine
# ---------------------------------------------------------------------------
def _bin_counter_user() -> str | None:
    user = st.session_state.get("bc_auth_user")
    return user if can_access_bin_counter(user) else None


def _render_bin_counter_login() -> None:
    st.subheader("Bin Counter sign-in")
    st.caption("Restricted to Superadmin, Stephanie, and Sunshine for now.")
    with st.form("bc_auth_form"):
        username = st.text_input("Username or email", placeholder="stephanie")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign in", type="primary")
    if submitted:
        user, err = verify_bin_counter_login(username, password, st.secrets)
        if err:
            st.error(err)
        else:
            st.session_state["bc_auth_user"] = user
            st.session_state["app_tool"] = "Bin Counter"
            st.rerun()


with st.sidebar:
    st.title("Tools")
    bc_user = _bin_counter_user()
    if bc_user:
        st.success(f"Signed in: {DISPLAY_NAMES.get(bc_user, bc_user)}")
        if st.button("Sign out of Bin Counter", key="bc_sign_out"):
            st.session_state.pop("bc_auth_user", None)
            _reset_bin_counter_state()
            st.session_state["app_tool"] = "FBA INV Report Checker"
            st.rerun()
        tool_options = ["Bin Counter", "FBA INV Report Checker"]
    else:
        st.caption("Bin Counter is hidden until an allowed user signs in.")
        tool_options = ["FBA INV Report Checker", "Sign in to Bin Counter"]

    current = st.session_state.get("app_tool")
    if current not in tool_options:
        st.session_state["app_tool"] = tool_options[0]

    tool = st.radio(
        "Choose a tool",
        options=tool_options,
        key="app_tool",
    )
    st.divider()

if tool == "Bin Counter" and _bin_counter_user():
    render_bin_counter()
elif tool == "Sign in to Bin Counter":
    _render_bin_counter_login()
else:
    render_report_checker()
