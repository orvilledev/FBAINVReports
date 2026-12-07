import io
from collections import Counter

import pandas as pd
import streamlit as st

from correct_workbook import CorrectionError, correct_workbook, correction_summary, plan_correction
from schema_compare import compare, load_reference, read_structure

st.set_page_config(page_title="FBA INV Report Checker", page_icon="📊", layout="wide")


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
