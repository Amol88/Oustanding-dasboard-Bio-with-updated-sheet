import io
from datetime import date

import pandas as pd
import streamlit as st
from openpyxl import Workbook

from app import (
    extract_payment_references,
    finalize_payment_references,
    read_master_backup,
    read_register,
    write_payment_and_receipt_sheets,
)

st.set_page_config(
    page_title="Receipt & Payment Reference Tracker",
    page_icon="💳",
    layout="wide",
)

st.title("💳 Date-wise Receipt & Payment Reference Tracker (Chq.No. Basis)")

pay_ref_df = st.session_state.get("payment_ref_df", pd.DataFrame())
as_on_date = st.session_state.get("as_on_date", date.today())

with st.sidebar:
    st.header("Direct Upload (Optional)")
    st.caption("Agar aapne Main Page par files upload kar di hain, toh yahan kuch upload karne ki zaroorat nahi hai.")
    direct_ml = st.file_uploader("Multi Ledger Sheet (.xlsx)", type=["xlsx", "xls"], key="pr_ml")
    direct_backup = st.file_uploader("Ya Master Backup (.xlsx)", type=["xlsx"], key="pr_bk")

if direct_ml:
    with st.spinner("Multi Ledger se Receipt & Payment References extract ho rahe hain..."):
        ml_df = read_register(direct_ml.getvalue())
        pay_ref_df = finalize_payment_references(extract_payment_references(ml_df))
        st.session_state["payment_ref_df"] = pay_ref_df
elif direct_backup:
    with st.spinner("Master Backup se Receipt & Payment References load ho rahe hain..."):
        _, _, _, bk_pay_ref = read_master_backup(direct_backup.getvalue())
        pay_ref_df = finalize_payment_references(bk_pay_ref)
        st.session_state["payment_ref_df"] = pay_ref_df

if pay_ref_df is None or pay_ref_df.empty:
    st.info(
        "Data dekhne ke liye ya toh left sidebar mein **app** (Main Page) par apni files upload karein, "
        "ya yahin sidebar mein apni **Multi Ledger (.xlsx)** file upload karein."
    )
    st.stop()

# Standalone 2-Sheet Excel Download (Receipt Reference + Payment Reference with built-in Search Box)
wb = Workbook()
wb.remove(wb.active)
write_payment_and_receipt_sheets(wb, pay_ref_df)
out_buf = io.BytesIO()
wb.save(out_buf)
out_buf.seek(0)

st.download_button(
    label="⬇️ Download 2-Sheet Receipt & Payment Reference (.xlsx)",
    data=out_buf.getvalue(),
    file_name=f"Receipt_Payment_Reference_{as_on_date.strftime('%d-%b-%Y')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

receipt_df = pay_ref_df[pay_ref_df["Flow"] == "Receipt (In)"].copy()
payment_df = pay_ref_df[pay_ref_df["Flow"] == "Payment (Out)"].copy()


def render_ref_section(df: pd.DataFrame, key_prefix: str, label: str):
    if df.empty:
        st.info(f"Koi {label} entry nahi mili.")
        return

    slicer_col, main_col = st.columns([1.2, 3.8], gap="large")

    with slicer_col:
        st.markdown(f"### 🎛️ {label} Filters")
        q_txt = st.text_input(
            "🔍 Search (Party / Branch / Chq.No. / Bill No)",
            value="",
            key=f"{key_prefix}_search",
            placeholder="e.g. Cipla, SCBLN, ISS-0094...",
        ).strip()

        grp_opts = sorted(df["Party Group"].dropna().unique().tolist())
        sel_grps = st.multiselect(
            "Party / Company Group (Khali = All)",
            options=grp_opts,
            default=[],
            key=f"{key_prefix}_groups",
        )

        fy_opts = sorted(df["Financial Year"].dropna().unique().tolist())
        sel_fys = st.multiselect(
            "Financial Year (Khali = All)",
            options=fy_opts,
            default=[],
            key=f"{key_prefix}_fys",
        )

    filtered = df.copy()
    if sel_grps:
        filtered = filtered[filtered["Party Group"].isin(sel_grps)]
    if sel_fys:
        filtered = filtered[filtered["Financial Year"].isin(sel_fys)]
    if q_txt:
        mask = (
            filtered["Chq.No. / Payment Ref"].astype(str).str.contains(q_txt, case=False, na=False)
            | filtered["Party Group"].astype(str).str.contains(q_txt, case=False, na=False)
            | filtered["Party Name (Branch)"].astype(str).str.contains(q_txt, case=False, na=False)
            | filtered["Bill No(s)"].astype(str).str.contains(q_txt, case=False, na=False)
        )
        filtered = filtered[mask]

    with main_col:
        unique_refs = filtered["Chq.No. / Payment Ref"].nunique()
        total_bills_paid = int(filtered["Entry Bills Count"].sum())
        tot_amt = filtered["Entry Amount"].sum()

        k1, k2, k3 = st.columns(3)
        k1.metric("Unique Refs", f"{unique_refs:,}")
        k2.metric("Total Bills Covered", f"{total_bills_paid:,}")
        k3.metric(f"Total {label} Amount", f"₹{tot_amt:,.2f}")

        st.markdown(f"#### 📅 Date-wise {label} Summary")
        summary_df = (
            filtered.groupby(["Payment Date", "Chq.No. / Payment Ref"], dropna=False)
            .agg(
                Party_Groups=("Party Group", lambda s: ", ".join(sorted(set(s.dropna().astype(str))))),
                Branches_Count=("Party Name (Branch)", "nunique"),
                Total_Bills=("Entry Bills Count", "sum"),
                All_Bills=("Bill No(s)", lambda s: ", ".join([b for b in s if b])),
                Total_Amount=("Entry Amount", "sum"),
            )
            .reset_index()
            .sort_values(by=["Payment Date", "Chq.No. / Payment Ref"], ascending=[True, True])
        )
        summary_df["Payment Date"] = summary_df["Payment Date"].dt.strftime("%d/%m/%Y")
        summary_df = summary_df.rename(
            columns={
                "Party_Groups": "Party Group(s)",
                "Branches_Count": "Branches",
                "Total_Bills": "No. of Bills",
                "All_Bills": "Bill No(s)",
                "Total_Amount": "Total Ref Amount",
            }
        )
        st.dataframe(
            summary_df.style.format({"Total Ref Amount": "₹{:,.2f}"}),
            use_container_width=True,
            height=300,
        )

        st.markdown(f"#### 📋 Detailed Branch & Bill Breakdown ({label})")
        detail_df = filtered.drop(columns=["Flow"], errors="ignore").copy()
        detail_df["Payment Date"] = detail_df["Payment Date"].dt.strftime("%d/%m/%Y")
        st.dataframe(
            detail_df.style.format({"Total Ref Amount": "₹{:,.2f}", "Entry Amount": "₹{:,.2f}"}),
            use_container_width=True,
            height=360,
        )


tab1, tab2 = st.tabs([
    f"📥 Receipt Reference ({receipt_df['Chq.No. / Payment Ref'].nunique() if not receipt_df.empty else 0} Refs)",
    f"📤 Payment Reference ({payment_df['Chq.No. / Payment Ref'].nunique() if not payment_df.empty else 0} Refs)",
])

with tab1:
    render_ref_section(receipt_df, "rcpt", "Receipt")

with tab2:
    render_ref_section(payment_df, "pay", "Payment")
