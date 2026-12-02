from io import BytesIO
import pandas as pd
import streamlit as st
from ops_updater_jqc import process_ops_files


st.set_page_config(page_title="JQC to OPS Updater", layout="wide")
st.title("JQC → Lumos & Mined OPS Updater")
st.caption("Upload JQC, Lumos OPS, and Mined OPS workbooks to update OFFER, SEGOMA SEALED, and SEGOMA QC DONE.")

# --- 1. File Upload Section ---
col1, col2, col3 = st.columns(3)
with col1:
    jqc_file = st.file_uploader("File A: JQC Excel (.xlsx)", type=["xlsx"])
with col2:
    lumos_file = st.file_uploader("File B: Lumos OPS (.xlsx)", type=["xlsx"])
with col3:
    mined_file = st.file_uploader("File C: Mined OPS (.xlsx)", type=["xlsx"])

all_uploaded = jqc_file is not None and lumos_file is not None and mined_file is not None

if st.button("Process & Update OPS Files", type="primary", disabled=not all_uploaded):
    progress_bar = st.progress(0.0)
    status_text = st.empty()

    def update_progress(fraction, message):
        progress_bar.progress(min(max(fraction, 0.0), 1.0))
        status_text.text(message)

    try:
        results = process_ops_files(
            jqc_bytes=jqc_file.getvalue(),
            lumos_bytes=lumos_file.getvalue(),
            mined_bytes=mined_file.getvalue(),
            progress_callback=update_progress,
        )
        progress_bar.progress(1.0)
        status_text.success("Processing complete!")

        st.session_state["ops_results"] = results
        st.session_state["lumos_name"] = f"Updated_{lumos_file.name}"
        st.session_state["mined_name"] = f"Updated_{mined_file.name}"
    except Exception as exc:
        st.error(f"Error while processing files: {exc}")

# --- 2. Results, Audit Tables & Downloads ---
if "ops_results" in st.session_state:
    res = st.session_state["ops_results"]

    updated_df = pd.DataFrame(res["updated"])
    flagged_df = pd.DataFrame(res["flagged"])
    missing_df = pd.DataFrame(res["missing"])

    st.divider()

    # Summary Metrics
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("JQC Rows Read", res["total_jqc_rows"])
    m2.metric("Cells Updated", len(updated_df))
    m3.metric("Flagged Cells (Untouched)", len(flagged_df))
    m4.metric("Missing SKU + PO", len(missing_df))

    # Download Buttons
    st.subheader("Download Updated Files")
    d1, d2, d3 = st.columns(3)
    with d1:
        st.download_button(
            label="⬇️ Download Updated Lumos OPS",
            data=res["lumos_bytes"],
            file_name=st.session_state["lumos_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with d2:
        st.download_button(
            label="⬇️ Download Updated Mined OPS",
            data=res["mined_bytes"],
            file_name=st.session_state["mined_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with d3:
        # Export complete audit log (Updated, Flagged, Missing) to one Excel file
        audit_buffer = BytesIO()
        with pd.ExcelWriter(audit_buffer, engine="openpyxl") as writer:
            updated_df.to_excel(writer, sheet_name="Updated", index=False)
            flagged_df.to_excel(writer, sheet_name="Flagged", index=False)
            missing_df.to_excel(writer, sheet_name="Missing", index=False)
        audit_buffer.seek(0)

        st.download_button(
            label="⬇️ Download Audit Report (.xlsx)",
            data=audit_buffer.getvalue(),
            file_name="JQC_OPS_Audit_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    # Detailed Audit Tabs
    st.subheader("Detailed Processing Report")
    file_filter = st.radio(
        "Filter tables by OPS file:",
        options=["All", "Lumos OPS", "Mined OPS"],
        horizontal=True,
    )

    def filter_df(df):
        if df.empty or file_filter == "All":
            return df
        return df[df["File"] == file_filter]

    tab_upd, tab_flg, tab_mis = st.tabs([
        f"✅ Updated ({len(filter_df(updated_df))})",
        f"⚠️ Flagged / Untouched ({len(filter_df(flagged_df))})",
        f"❌ Missing SKU + PO ({len(filter_df(missing_df))})",
    ])

    with tab_upd:
        df_show = filter_df(updated_df)
        if df_show.empty:
            st.info("No cells were updated for the selected filter.")
        else:
            st.dataframe(df_show, width="stretch", hide_index=True)

    with tab_flg:
        df_show = filter_df(flagged_df)
        if df_show.empty:
            st.success("No flagged cells!")
        else:
            st.dataframe(df_show, width="stretch", hide_index=True)

    with tab_mis:
        df_show = filter_df(missing_df)
        if df_show.empty:
            st.success("All JQC SKU + PO combinations were found!")
        else:
            st.dataframe(df_show, width="stretch", hide_index=True)