"""
Excel Audit Tool — Streamlit MVP
Upload any Excel workbook → instant structured audit with colour-coded download.
"""

import pandas as pd
import streamlit as st

from audit import audit_workbook, create_marked_up_copy


def metric_card(label: str, value: int, colour: str) -> None:
    st.markdown(
        f"""
        <div style="background:{colour};padding:14px 18px;border-radius:8px;text-align:center;">
            <div style="font-size:28px;font-weight:700;color:#1e293b;">{value}</div>
            <div style="font-size:13px;color:#475569;margin-top:4px;">{label}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ── Page config ──────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Excel Audit Tool",
    page_icon="🔍",
    layout="wide",
)

st.title("🔍 Excel Audit Tool")
st.caption("Upload any Excel workbook for an instant structured audit — formulas, hardcodes, blank gaps, and a colour-coded marked-up download.")

# ── Upload ────────────────────────────────────────────────────────────────────

uploaded = st.file_uploader("Upload an Excel workbook (.xlsx, .xlsm)", type=["xlsx", "xlsm"])

if not uploaded:
    st.info("Upload a workbook above to begin. Supports .xlsx and .xlsm files up to ~50 MB.")
    with st.expander("What does this tool check?"):
        st.markdown(
            """
| Check | What it flags |
|---|---|
| **Sheet Inventory** | All sheets, hidden status, row/column counts, formula count |
| **Formula Extraction** | Every cell with a formula, cross-sheet reference flag |
| **Hardcoded Numbers** | Non-zero numeric values adjacent to formula cells — common audit risk |
| **Blank Cells** | Gaps inside the used range (may indicate missing data or broken formulas) |
| **Colour-Coded Download** | Blue = formula · Yellow = hardcode · Orange = blank |
"""
        )
    st.stop()

# ── Run audit ─────────────────────────────────────────────────────────────────

file_bytes = uploaded.read()

with st.spinner("Analysing workbook…"):
    wb, results = audit_workbook(file_bytes)

n_sheets = len(results["sheets"])
n_formulas = len(results["formulas"])
n_hardcodes = len(results["hardcodes"])
n_blanks = len(results["blanks"])

# ── Summary metrics ───────────────────────────────────────────────────────────

st.markdown("### Audit Summary")
cols = st.columns(4)
with cols[0]:
    metric_card("Sheets", n_sheets, "#e0f2fe")
with cols[1]:
    metric_card("Formulas found", n_formulas, "#dbeafe")
with cols[2]:
    metric_card("Hardcoded numbers", n_hardcodes, "#fef9c3")
with cols[3]:
    metric_card("Blank cells (used range)", n_blanks, "#ffedd5")

st.markdown("---")

# ── Tabs ──────────────────────────────────────────────────────────────────────

tab_sheets, tab_formulas, tab_hard, tab_blanks, tab_download = st.tabs(
    ["📋 Sheet Inventory", "🔢 Formulas", "⚠️ Hardcoded Numbers", "⬜ Blank Cells", "⬇️ Download"]
)

with tab_sheets:
    st.markdown("#### Sheet Inventory")
    if results["sheets"]:
        df = pd.DataFrame(results["sheets"])
        hidden_mask = df["Hidden"] == "Yes"
        st.dataframe(
            df.style.apply(
                lambda col: ["background-color: #fef9c3" if v else "" for v in hidden_mask],
                subset=["Hidden"],
            ),
            use_container_width=True,
            hide_index=True,
        )
        hidden_count = hidden_mask.sum()
        if hidden_count:
            st.warning(f"{hidden_count} hidden sheet(s) detected — review before sharing externally.")
    else:
        st.info("No sheets found.")

with tab_formulas:
    st.markdown("#### Formula Inventory")
    if results["formulas"]:
        df = pd.DataFrame(results["formulas"])
        cross_sheet_count = (df["Cross-Sheet Ref"] == "Yes").sum()
        st.caption(f"{len(df):,} formula cells across {df['Sheet'].nunique()} sheet(s). {cross_sheet_count} with cross-sheet references.")
        filter_cross = st.checkbox("Show cross-sheet references only", key="cross_filter")
        if filter_cross:
            df = df[df["Cross-Sheet Ref"] == "Yes"]
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.success("No formula cells found.")

with tab_hard:
    st.markdown("#### Hardcoded Numbers")
    st.caption("Non-zero numeric values found adjacent to formula cells. These may be assumptions that should be in an inputs sheet rather than embedded next to calculations.")
    if results["hardcodes"]:
        df = pd.DataFrame(results["hardcodes"])
        sheets = ["All"] + sorted(df["Sheet"].unique().tolist())
        selected = st.selectbox("Filter by sheet", sheets, key="hard_sheet")
        if selected != "All":
            df = df[df["Sheet"] == selected]
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.success("No suspicious hardcoded numbers detected.")

with tab_blanks:
    st.markdown("#### Blank Cells in Used Range")
    st.caption("Blank cells within the workbook's used range. Large clusters may indicate missing data or broken formulas.")
    if results["blanks"]:
        df = pd.DataFrame(results["blanks"])
        summary = df.groupby("Sheet").size().reset_index(name="Blank Count")
        st.dataframe(summary, use_container_width=True, hide_index=True)

        with st.expander(f"Show all {len(df):,} blank cells"):
            sheets = ["All"] + sorted(df["Sheet"].unique().tolist())
            sel = st.selectbox("Filter by sheet", sheets, key="blank_sheet")
            if sel != "All":
                df = df[df["Sheet"] == sel]
            st.dataframe(df[["Sheet", "Cell", "Row", "Column"]], use_container_width=True, hide_index=True)
    else:
        st.success("No blank cells in used range.")

with tab_download:
    st.markdown("#### Colour-Coded Marked-Up Workbook")
    st.markdown(
        """
Cells are highlighted by type:
- 🔵 **Blue** (`#BDD7EE`) — Formula cells
- 🟡 **Yellow** (`#FFFF99`) — Hardcoded numbers adjacent to formulas
- 🟠 **Orange** (`#FFD27F`) — Blank cells inside used range
"""
    )
    marked_bytes = create_marked_up_copy(wb, results)
    filename = uploaded.name.replace(".xlsx", "_audited.xlsx").replace(".xlsm", "_audited.xlsx")
    st.download_button(
        label="⬇️ Download marked-up workbook",
        data=marked_bytes,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption(f"File: {filename} · {len(marked_bytes) / 1024:.1f} KB")
