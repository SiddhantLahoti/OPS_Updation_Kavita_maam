from io import BytesIO
import pandas as pd
import streamlit as st
from ops_updater_jqc import process_ops_files
from ops_updater_wod import process_wod_files


st.set_page_config(page_title="OPS Automation Suite", layout="wide")
st.title("Lumos & Mined OPS Updater")
st.caption("Upload JQC or WOD Tariff along with Lumos OPS, Mined OPS, or both.")

main_tab_jqc, main_tab_wod = st.tabs(["📄 JQC CSV", "📦 WOD Tariff"])


# ==============================================================================
# TAB 1: JQC CSV
# ==============================================================================
with main_tab_jqc:
    st.subheader("JQC → Lumos & Mined OPS Updater")
    st.caption("Upload JQC and at least one OPS workbook (Lumos OPS, Mined OPS, or both) to update OFFER, SEGOMA SEALED, and SEGOMA QC DONE.")

    col1, col2, col3 = st.columns(3)
    with col1:
        jqc_file = st.file_uploader("File A: JQC Excel (.xlsx) *", type=["xlsx"], key="jqc_file")
    with col2:
        lumos_jqc_file = st.file_uploader("File B: Lumos OPS (.xlsx) (Optional)", type=["xlsx"], key="lumos_jqc_file")
    with col3:
        mined_jqc_file = st.file_uploader("File C: Mined OPS (.xlsx) (Optional)", type=["xlsx"], key="mined_jqc_file")

    jqc_ready = jqc_file is not None and (lumos_jqc_file is not None or mined_jqc_file is not None)

    if st.button("Process & Update OPS Files (JQC)", type="primary", disabled=not jqc_ready, key="btn_jqc"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def update_progress_jqc(fraction, message):
            progress_bar.progress(min(max(fraction, 0.0), 1.0))
            status_text.text(message)

        try:
            results = process_ops_files(
                jqc_bytes=jqc_file.getvalue(),
                lumos_bytes=lumos_jqc_file.getvalue() if lumos_jqc_file else None,
                mined_bytes=mined_jqc_file.getvalue() if mined_jqc_file else None,
                progress_callback=update_progress_jqc,
            )
            progress_bar.progress(1.0)
            status_text.success("JQC processing complete!")

            st.session_state["ops_results"] = results
            st.session_state["lumos_name"] = f"Updated_{lumos_jqc_file.name}" if lumos_jqc_file else None
            st.session_state["mined_name"] = f"Updated_{mined_jqc_file.name}" if mined_jqc_file else None
        except Exception as exc:
            st.error(f"Error while processing JQC files: {exc}")

    if "ops_results" in st.session_state:
        res = st.session_state["ops_results"]
        has_lumos = res["lumos_bytes"] is not None
        has_mined = res["mined_bytes"] is not None

        updated_df = pd.DataFrame(res["updated"])
        flagged_df = pd.DataFrame(res["flagged"])
        missing_df = pd.DataFrame(res["missing"])

        st.divider()

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("JQC Rows Read", res["total_jqc_rows"])
        m2.metric("Cells Updated", len(updated_df))
        m3.metric("Flagged Cells (Untouched)", len(flagged_df))
        m4.metric("Missing SKU + PO", len(missing_df))

        st.subheader("Download Updated Files")
        dl_items = []
        if has_lumos:
            dl_items.append(("⬇️ Download Updated Lumos OPS", res["lumos_bytes"], st.session_state["lumos_name"], "dl_jqc_lumos"))
        if has_mined:
            dl_items.append(("⬇️ Download Updated Mined OPS", res["mined_bytes"], st.session_state["mined_name"], "dl_jqc_mined"))

        audit_buffer = BytesIO()
        with pd.ExcelWriter(audit_buffer, engine="openpyxl") as writer:
            updated_df.to_excel(writer, sheet_name="Updated", index=False)
            flagged_df.to_excel(writer, sheet_name="Flagged", index=False)
            missing_df.to_excel(writer, sheet_name="Missing", index=False)
        audit_buffer.seek(0)
        dl_items.append(("⬇️ Download Audit Report (.xlsx)", audit_buffer.getvalue(), "JQC_OPS_Audit_Report.xlsx", "dl_jqc_audit"))

        dl_cols = st.columns(len(dl_items))
        for col, (label, data, fname, btn_key) in zip(dl_cols, dl_items):
            with col:
                st.download_button(
                    label=label,
                    data=data,
                    file_name=fname,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key=btn_key,
                )

        st.subheader("Detailed Processing Report")
        if has_lumos and has_mined:
            file_filter = st.radio(
                "Filter tables by OPS file:",
                options=["All", "Lumos OPS", "Mined OPS"],
                horizontal=True,
                key="filter_jqc",
            )
        else:
            file_filter = "All"

        def filter_jqc_df(df):
            if df.empty or file_filter == "All":
                return df
            return df[df["File"] == file_filter]

        tab_upd, tab_flg, tab_mis = st.tabs([
            f"✅ Updated ({len(filter_jqc_df(updated_df))})",
            f"⚠️ Flagged / Untouched ({len(filter_jqc_df(flagged_df))})",
            f"❌ Missing SKU + PO ({len(filter_jqc_df(missing_df))})",
        ])

        with tab_upd:
            df_show = filter_jqc_df(updated_df)
            if df_show.empty:
                st.info("No cells were updated for the selected filter.")
            else:
                st.dataframe(df_show, width="stretch", hide_index=True)

        with tab_flg:
            df_show = filter_jqc_df(flagged_df)
            if df_show.empty:
                st.success("No flagged cells!")
            else:
                st.dataframe(df_show, width="stretch", hide_index=True)

        with tab_mis:
            df_show = filter_jqc_df(missing_df)
            if df_show.empty:
                st.success("All JQC SKU + PO combinations were found!")
            else:
                st.dataframe(df_show, width="stretch", hide_index=True)


# ==============================================================================
# TAB 2: WOD TARIFF
# ==============================================================================
with main_tab_wod:
    st.subheader("WOD Tariff → Lumos & Mined OPS Updater")
    st.caption(
        "Upload WOD Tariff and at least one OPS workbook (Lumos OPS, Mined OPS, or both). "
        "Combines 'Casting Return Invoice Qty' by 'LCM Order NO' and adds the total to 'Received'."
    )

    w_col1, w_col2, w_col3 = st.columns(3)
    with w_col1:
        wod_file = st.file_uploader("File A: WOD Tariff (.xlsx) *", type=["xlsx"], key="wod_file")
    with w_col2:
        lumos_wod_file = st.file_uploader("File B: Lumos OPS (.xlsx) (Optional)", type=["xlsx"], key="lumos_wod_file")
    with w_col3:
        mined_wod_file = st.file_uploader("File C: Mined OPS (.xlsx) (Optional)", type=["xlsx"], key="mined_wod_file")

    wod_ready = wod_file is not None and (lumos_wod_file is not None or mined_wod_file is not None)

    if st.button("Process & Update OPS Files (WOD Tariff)", type="primary", disabled=not wod_ready, key="btn_wod"):
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def update_progress_wod(fraction, message):
            progress_bar.progress(min(max(fraction, 0.0), 1.0))
            status_text.text(message)

        try:
            wod_results = process_wod_files(
                wod_bytes=wod_file.getvalue(),
                lumos_bytes=lumos_wod_file.getvalue() if lumos_wod_file else None,
                mined_bytes=mined_wod_file.getvalue() if mined_wod_file else None,
                progress_callback=update_progress_wod,
            )
            progress_bar.progress(1.0)
            status_text.success("WOD Tariff processing complete!")

            st.session_state["wod_results"] = wod_results
            st.session_state["wod_lumos_name"] = f"Updated_{lumos_wod_file.name}" if lumos_wod_file else None
            st.session_state["wod_mined_name"] = f"Updated_{mined_wod_file.name}" if mined_wod_file else None
        except Exception as exc:
            st.error(f"Error while processing WOD Tariff files: {exc}")

    if "wod_results" in st.session_state:
        wres = st.session_state["wod_results"]
        w_has_lumos = wres["lumos_bytes"] is not None
        w_has_mined = wres["mined_bytes"] is not None

        summary_df = pd.DataFrame(wres["summary_table"])
        wod_updated_df = pd.DataFrame(wres["updated"])
        wod_flagged_df = pd.DataFrame(wres["flagged"])
        wod_missing_df = pd.DataFrame(wres["missing"])

        st.divider()

        wm1, wm2, wm3, wm4, wm5 = st.columns(5)
        wm1.metric("WOD Data Rows", wres["total_wod_rows"])
        wm2.metric("Unique LCM Orders (>0 Qty)", wres["unique_orders_count"])
        wm3.metric("OPS Orders Updated", len(wod_updated_df))
        wm4.metric("Duplicates / Flagged", len(wod_flagged_df))
        wm5.metric("Missing Orders", len(wod_missing_df))

        if wres["both_files_orders"]:
            st.info(
                f"Note: {len(wres['both_files_orders'])} LCM Order(s) appeared in BOTH Lumos OPS and Mined OPS "
                f"and were updated in both: {', '.join(wres['both_files_orders'][:10])}"
                + ("..." if len(wres["both_files_orders"]) > 10 else "")
            )

        st.subheader("📊 Processing Summary & Reconciliation Stats")
        st.dataframe(summary_df, width="stretch", hide_index=True)

        st.subheader("Download Updated Files")
        w_dl_items = []
        if w_has_lumos:
            w_dl_items.append(("⬇️ Download Updated Lumos OPS", wres["lumos_bytes"], st.session_state["wod_lumos_name"], "dl_wod_lumos"))
        if w_has_mined:
            w_dl_items.append(("⬇️ Download Updated Mined OPS", wres["mined_bytes"], st.session_state["wod_mined_name"], "dl_wod_mined"))

        wod_audit_buffer = BytesIO()
        with pd.ExcelWriter(wod_audit_buffer, engine="openpyxl") as writer:
            summary_df.to_excel(writer, sheet_name="Summary Stats", index=False)
            wod_updated_df.to_excel(writer, sheet_name="Updated", index=False)
            wod_missing_df.to_excel(writer, sheet_name="Missing Orders", index=False)
            wod_flagged_df.to_excel(writer, sheet_name="Duplicates & Flagged", index=False)
        wod_audit_buffer.seek(0)
        w_dl_items.append(("⬇️ Download WOD Audit Report (.xlsx)", wod_audit_buffer.getvalue(), "WOD_OPS_Audit_Report.xlsx", "dl_wod_audit"))

        w_dl_cols = st.columns(len(w_dl_items))
        for col, (label, data, fname, btn_key) in zip(w_dl_cols, w_dl_items):
            with col:
                st.download_button(
                    label=label,
                    data=data,
                    file_name=fname,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key=btn_key,
                )

        st.subheader("Detailed Reconciliation Report")
        if w_has_lumos and w_has_mined:
            wod_file_filter = st.radio(
                "Filter OPS-specific tables by file:",
                options=["All", "Lumos OPS", "Mined OPS"],
                horizontal=True,
                key="filter_wod",
            )
        else:
            wod_file_filter = "All"

        def filter_wod_df(df):
            if df.empty or wod_file_filter == "All" or "File" not in df.columns:
                return df
            return df[df["File"] == wod_file_filter]

        missing_tab_label = (
            f"❌ Missing Across Both OPS ({len(wod_missing_df)})"
            if (w_has_lumos and w_has_mined)
            else f"❌ Missing Orders ({len(wod_missing_df)})"
        )

        wtab_upd, wtab_mis, wtab_flg = st.tabs([
            f"✅ Updated Orders ({len(filter_wod_df(wod_updated_df))})",
            missing_tab_label,
            f"⚠️ Duplicates & Flagged ({len(filter_wod_df(wod_flagged_df))})",
        ])

        with wtab_upd:
            df_show = filter_wod_df(wod_updated_df)
            if df_show.empty:
                st.info("No orders were updated for the selected filter.")
            else:
                st.dataframe(df_show, width="stretch", hide_index=True)

        with wtab_mis:
            if wod_missing_df.empty:
                st.success("All WOD Tariff LCM Orders were found!")
            else:
                st.dataframe(wod_missing_df, width="stretch", hide_index=True)

        with wtab_flg:
            df_show = filter_wod_df(wod_flagged_df)
            if df_show.empty:
                st.success("No duplicate orders or flagged cells!")
            else:
                st.dataframe(df_show, width="stretch", hide_index=True)