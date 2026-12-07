import io
from collections import Counter

import pandas as pd
import streamlit as st

from correct_workbook import build_correction_plan, correct_workbook, correction_summary
from schema_compare import compare, load_reference, read_structure

st.set_page_config(page_title="FBA INV Report Checker", page_icon="📊", layout="wide")

ORDER_KINDS = {"Tab out of order", "Column out of order"}


@st.cache_data(show_spinner=False, max_entries=5)
def structure_from_bytes(data: bytes) -> list[dict]:
    return read_structure(io.BytesIO(data))


@st.cache_data(show_spinner=False, max_entries=3)
def corrected_bytes(data: bytes, source_name: str) -> tuple[bytes, tuple[str, ...]]:
    """Cache corrected workbook by file contents. source_name is only for cache key clarity."""
    ref = load_reference()["tabs"]
    out, plan = correct_workbook(data, ref)
    return out, tuple(plan["actions"])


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
    st.stop()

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
        st.stop()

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

    plan = build_correction_plan(ref_tabs, up_tabs)
    order_diffs = [d for d in diffs if d.kind in ORDER_KINDS]
    other_diffs = [d for d in diffs if d.kind not in ORDER_KINDS]

    st.markdown("### Correct misaligned tabs / columns")
    if plan["can_correct"]:
        st.info(
            "These differences are **order-only**. You can download a corrected workbook where "
            "misaligned tabs and columns are **moved** into the reference positions. "
            "Cell data, values, and formatting are not changed — only positions."
        )
        st.markdown(correction_summary(plan))
        if other_diffs:
            st.warning(
                f"{len(other_diffs)} other difference(s) (missing / extra / renamed) "
                "cannot be fixed by moving and will still appear after correction."
            )

        stem, _, ext = uploaded.name.rpartition(".")
        out_name = f"{stem or uploaded.name}_corrected.{ext or 'xlsx'}"

        if st.button("Build corrected file", type="primary"):
            with st.spinner(
                "Reordering misaligned tabs/columns only (data and formatting unchanged) ..."
            ):
                try:
                    out, actions = corrected_bytes(file_bytes, uploaded.name)
                    st.session_state["corrected_file"] = out
                    st.session_state["corrected_name"] = out_name
                    st.session_state["corrected_actions"] = actions
                    st.session_state["corrected_source_id"] = _file_id
                except Exception as exc:
                    st.session_state.pop("corrected_file", None)
                    st.error(f"Could not build corrected file: {exc}")

        if st.session_state.get("corrected_file"):
            fixed = st.session_state["corrected_file"]
            fixed_name = st.session_state.get("corrected_name", out_name)
            st.success("Corrected file ready. Download it below, then re-upload to verify.")
            after = compare(ref_tabs, read_structure(io.BytesIO(fixed)))
            remaining = after["differences"]
            order_left = [d for d in remaining if d.kind in ORDER_KINDS]
            if not order_left:
                st.success("✅ All misalignment (order) issues were fixed in the corrected file.")
            else:
                st.error(f"{len(order_left)} order issue(s) still remain after correction.")
            if remaining:
                st.caption(
                    f"{len(remaining)} difference(s) still present after correction "
                    "(non-order issues are expected to remain)."
                )
            else:
                st.success("✅ CLEARED — Corrected file matches the reference tabs and columns.")
            st.download_button(
                "Download corrected Excel file",
                data=fixed,
                file_name=fixed_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    elif order_diffs:
        st.warning(
            "Order differences were flagged, but automatic correction is not available "
            "because the tab/column sets are not a pure rearrangement of the reference "
            "(e.g. missing, extra, or renamed items are mixed in)."
        )
    else:
        st.caption(
            "No tab/column misalignment to auto-correct. "
            "Only order issues can be fixed by moving; missing, extra, or renamed items cannot."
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
