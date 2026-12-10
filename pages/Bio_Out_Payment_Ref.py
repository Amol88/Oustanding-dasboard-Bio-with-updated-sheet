import io
import re
from datetime import date

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Receipt & Payment Reference Tracker",
    page_icon="💳",
    layout="wide",
)

# ---------- SELF-CONTAINED HELPER FUNCTIONS ----------

def find_header_row(file_bytes: bytes, required_cols=("Type", "Serial")) -> int:
    preview = pd.read_excel(io.BytesIO(file_bytes), header=None, nrows=20, dtype=str)
    for idx, row in preview.iterrows():
        vals = {str(v).strip().lower() for v in row.dropna().values}
        if all(c.lower() in vals for c in required_cols):
            return int(idx)
    return 6


def read_register(file_bytes: bytes) -> pd.DataFrame:
    header_idx = find_header_row(file_bytes)
    df = pd.read_excel(io.BytesIO(file_bytes), header=header_idx, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how="all").reset_index(drop=True)


def extract_parent_party(party_name: str) -> str:
    if not isinstance(party_name, str) or not party_name.strip():
        return "UNKNOWN"
    s = party_name.strip().upper()
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.split(r"[-/,]", s)[0]
    s = re.sub(
        r"\b(PVT\.?|PRIVATE|LTD\.?|LIMITED|LLP|INC\.?|CORP\.?|CORPORATION|"
        r"UNIT[\s\-]*[IVX0-9]+|PHARMA(CEUTICALS?)?|LABORATORIES|LABS?|"
        r"INDUSTRIES|INDIA|SOLUTIONS|HEALTHCARE|LIFESCIENCES|BIOSCIENCES|"
        r"FORMULATION|R&D|CWH)\b",
        " ",
        s,
    )
    s = re.sub(r"[^A-Z0-9\s&]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    words = s.split()
    if not words:
        return party_name.strip().upper()
    return " ".join(words[:2]) if len(words) > 1 and len(words[0]) <= 3 else words[0]


def get_financial_year(dt) -> str:
    if pd.isna(dt):
        return "Unknown"
    yr = dt.year
    if dt.month >= 4:
        return f"{yr}-{str(yr + 1)[-2:]}"
    return f"{yr - 1}-{str(yr)[-2:]}"


def extract_payment_references(ml_df: pd.DataFrame) -> pd.DataFrame:
    if ml_df is None or ml_df.empty:
        return pd.DataFrame()
    if "Chq.No." not in ml_df.columns or "Particulars" not in ml_df.columns:
        return pd.DataFrame()

    df = ml_df.copy()
    is_hdr = (
        df["Type"].notna()
        & (df["Type"].astype(str).str.strip() != "")
        & df["Prefix"].isna()
        & df["Serial"].isna()
        & df["Date"].isna()
        & df["Particulars"].isna()
    )
    df["Party Name (Branch)"] = df["Type"].where(is_hdr).ffill().fillna("").astype(str).str.strip()

    has_chq = (
        df["Chq.No."].notna()
        & (df["Chq.No."].astype(str).str.strip() != "")
        & (df["Chq.No."].astype(str).str.strip().str.lower() != "nan")
    )
    is_bank_particular = df["Particulars"].astype(str).str.contains("ICICI", case=False, na=False)
    pay_df = df[has_chq & is_bank_particular].copy()

    if pay_df.empty:
        return pd.DataFrame()

    pay_df["Payment Date"] = pd.to_datetime(pay_df["Date"], errors="coerce")
    pay_df["Financial Year"] = pay_df["Payment Date"].apply(get_financial_year)
    pay_df["Chq.No. / Payment Ref"] = pay_df["Chq.No."].astype(str).str.strip()
    pay_df["Party Group"] = pay_df["Party Name (Branch)"].apply(extract_parent_party)
    pay_df["Debit_Num"] = pd.to_numeric(pay_df.get("Debit", 0), errors="coerce").fillna(0.0)
    pay_df["Credit_Num"] = pd.to_numeric(pay_df.get("Credit", 0), errors="coerce").fillna(0.0)
    pay_df["Flow"] = pay_df.apply(
        lambda r: "Receipt (In)" if r["Credit_Num"] > 0 else "Payment (Out)", axis=1
    )
    pay_df["Entry Amount"] = pay_df.apply(
        lambda r: r["Credit_Num"] if r["Credit_Num"] > 0 else r["Debit_Num"], axis=1
    )

    def parse_bills(narr):
        if pd.isna(narr):
            return []
        clean = str(narr).replace("_x000D_", " ").replace("\r", " ").replace("\n", " ")
        m = re.search(r"Bill\s*No\(s\)\s*:\s*(.*)", clean, re.IGNORECASE)
        if not m:
            return []
        return [tok.strip().upper() for tok in re.split(r"[,;\s]+", m.group(1)) if tok.strip()]

    bills_lists = pay_df["Narration"].apply(parse_bills)
    pay_df["Entry Bills Count"] = bills_lists.apply(len)
    pay_df["Bill No(s)"] = bills_lists.apply(lambda lst: ", ".join(lst))
    pay_df["Voucher Type"] = pay_df["Type"].fillna("").astype(str).str.strip()
    pay_df["Voucher Serial"] = pay_df["Serial"].fillna("").astype(str).str.strip()
    pay_df["Bank Account"] = pay_df["Particulars"].fillna("").astype(str).str.strip()

    cols = [
        "Payment Date",
        "Financial Year",
        "Chq.No. / Payment Ref",
        "Flow",
        "Voucher Type",
        "Voucher Serial",
        "Party Group",
        "Party Name (Branch)",
        "Entry Bills Count",
        "Bill No(s)",
        "Entry Amount",
        "Bank Account",
    ]
    return pay_df[cols].reset_index(drop=True)


def finalize_payment_references(pay_df: pd.DataFrame) -> pd.DataFrame:
    if pay_df is None or pay_df.empty:
        return pd.DataFrame()

    df = pay_df.copy()
    df["Payment Date"] = pd.to_datetime(df["Payment Date"], errors="coerce")
    df["Entry Bills Count"] = pd.to_numeric(df["Entry Bills Count"], errors="coerce").fillna(0).astype(int)
    df["Entry Amount"] = pd.to_numeric(df["Entry Amount"], errors="coerce").fillna(0.0)
    df = df.drop(columns=["Total Bills Under Ref", "Total Ref Amount"], errors="ignore")

    grp_cols = ["Payment Date", "Chq.No. / Payment Ref", "Flow"]
    grp_stats = (
        df.groupby(grp_cols, dropna=False)
        .agg(
            Total_Bills_Under_Ref=("Entry Bills Count", "sum"),
            Total_Ref_Amount=("Entry Amount", "sum"),
        )
        .reset_index()
    )

    df = df.merge(grp_stats, on=grp_cols, how="left")
    df = df.rename(
        columns={
            "Total_Bills_Under_Ref": "Total Bills Under Ref",
            "Total_Ref_Amount": "Total Ref Amount",
        }
    )

    out_cols = [
        "Payment Date",
        "Financial Year",
        "Chq.No. / Payment Ref",
        "Flow",
        "Party Group",
        "Party Name (Branch)",
        "Total Bills Under Ref",
        "Total Ref Amount",
        "Entry Bills Count",
        "Bill No(s)",
        "Entry Amount",
        "Bank Account",
        "Voucher Type",
        "Voucher Serial",
    ]
    out_cols = [c for c in out_cols if c in df.columns]
    return (
        df[out_cols]
        .sort_values(
            by=["Payment Date", "Chq.No. / Payment Ref", "Party Name (Branch)"],
            ascending=[True, True, True],
        )
        .reset_index(drop=True)
    )


def read_pay_ref_from_backup(backup_bytes: bytes) -> pd.DataFrame:
    xls = pd.ExcelFile(io.BytesIO(backup_bytes))
    if "Payment_Ref_Raw" in xls.sheet_names:
        return pd.read_excel(xls, sheet_name="Payment_Ref_Raw")
    return pd.DataFrame()


def write_single_ref_sheet_with_search(
    wb: Workbook,
    sheet_title: str,
    df: pd.DataFrame,
    data_sheet_name: str,
    is_receipt: bool = True,
):
    ws = wb.create_sheet(title=sheet_title)
    ws.views.sheetView[0].showGridLines = True

    ds = wb.create_sheet(title=data_sheet_name)
    ds.sheet_state = "hidden"

    banner_hex = "166534" if is_receipt else "9A3412"
    kpi_accent_fill = PatternFill("solid", fgColor="DCFCE7" if is_receipt else "FCE4D6")
    kpi_accent_font = Font(bold=True, size=12, color="166534" if is_receipt else "C00000")
    row_tint_fill = PatternFill("solid", fgColor="F0FDF4" if is_receipt else "FFF7ED")

    banner_fill = PatternFill("solid", fgColor=banner_hex)
    banner_font = Font(bold=True, size=14, color="FFFFFF")
    kpi_fill = PatternFill("solid", fgColor="EDF2F8")
    kpi_lbl_font = Font(bold=True, size=9, color="595959")
    kpi_val_font = Font(bold=True, size=12, color="1F4E78")
    search_fill = PatternFill("solid", fgColor="FFFBEB")
    search_font = Font(bold=True, size=10, color="000000")
    search_border = Border(
        left=Side(style="medium", color="D97706"),
        right=Side(style="medium", color="D97706"),
        top=Side(style="medium", color="D97706"),
        bottom=Side(style="medium", color="D97706"),
    )
    header_fill = PatternFill("solid", fgColor=banner_hex)
    header_font = Font(bold=True, color="FFFFFF", size=10)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    display_cols = [
        "Payment Date",
        "Financial Year",
        "Chq.No. / Payment Ref",
        "Party Group",
        "Party Name (Branch)",
        "Total Bills Under Ref",
        "Total Ref Amount",
        "Entry Bills Count",
        "Bill No(s)",
        "Entry Amount",
        "Bank Account",
    ]
    display_cols = [c for c in display_cols if df is not None and c in df.columns]

    if df is None or df.empty or not display_cols:
        ws["A1"] = f"Koi {sheet_title} data nahi mila."
        return

    out_df = df[display_cols].reset_index(drop=True)
    n_rows = len(out_df)
    last_col_ltr = get_column_letter(len(display_cols))

    ws.merge_cells(f"A1:{last_col_ltr}2")
    ws["A1"] = f"  Date-wise {sheet_title} Tracker (Chq.No. Basis)"
    ws["A1"].fill = banner_fill
    ws["A1"].font = banner_font
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 18
    ws.row_dimensions[2].height = 18

    ds["A1"] = "Match_Flag"
    ds["B1"] = 0
    for idx, col_name in enumerate(display_cols, start=3):
        ds.cell(row=1, column=idx, value=col_name)

    chq_ds_ltr = get_column_letter(3 + display_cols.index("Chq.No. / Payment Ref"))
    grp_ds_ltr = get_column_letter(3 + display_cols.index("Party Group"))
    br_ds_ltr = get_column_letter(3 + display_cols.index("Party Name (Branch)"))
    bill_ds_ltr = get_column_letter(3 + display_cols.index("Bill No(s)"))
    cnt_bills_ds_ltr = get_column_letter(3 + display_cols.index("Entry Bills Count"))
    amt_ds_ltr = get_column_letter(3 + display_cols.index("Entry Amount"))

    sh_ref = f"'{sheet_title}'"
    ds_ref = f"'{data_sheet_name}'"
    r_start = 2
    r_end = n_rows + 1

    for i, row in enumerate(out_df.itertuples(index=False, name=None), start=2):
        ds.cell(
            row=i,
            column=1,
            value=(
                f'=IF(TRIM({sh_ref}!$A$5)="",1,'
                f'IF(OR('
                f'ISNUMBER(SEARCH({sh_ref}!$A$5,{grp_ds_ltr}{i})),'
                f'ISNUMBER(SEARCH({sh_ref}!$A$5,{br_ds_ltr}{i})),'
                f'ISNUMBER(SEARCH({sh_ref}!$A$5,{chq_ds_ltr}{i})),'
                f'ISNUMBER(SEARCH({sh_ref}!$A$5,{bill_ds_ltr}{i}))'
                f'),1,0))'
            ),
        )
        ds.cell(row=i, column=2, value=f"=B{i-1}+A{i}")
        for offset, val in enumerate(row):
            c = ds.cell(row=i, column=3 + offset)
            if isinstance(val, pd.Timestamp):
                c.value = val.to_pydatetime() if pd.notna(val) else None
            else:
                c.value = None if pd.isna(val) else val

    flag_rng = f"{ds_ref}!$A${r_start}:$A${r_end}"
    cnt_rng = f"{ds_ref}!$B${r_start}:$B${r_end}"
    bills_rng = f"{ds_ref}!${cnt_bills_ds_ltr}${r_start}:${cnt_bills_ds_ltr}${r_end}"
    amt_rng = f"{ds_ref}!${amt_ds_ltr}${r_start}:${amt_ds_ltr}${r_end}"

    ws.row_dimensions[4].height = 19
    ws.row_dimensions[5].height = 25

    ws.merge_cells("A4:C4")
    ws["A4"] = "🔍 Search (Party / Branch / Chq.No. / Bill No)"
    ws["A4"].font = Font(bold=True, size=9, color="B45309")
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A5:C5")
    ws["A5"] = None
    ws["A5"].fill = search_fill
    ws["A5"].font = search_font
    ws["A5"].border = search_border
    ws["A5"].alignment = Alignment(horizontal="left", vertical="center")

    amt_lbl = "Total Receipt Amount (₹)" if is_receipt else "Total Payment Amount (₹)"
    kpis = [
        ("D", "E", "Matching Entries", f"=COUNTIF({flag_rng},1)", "#,##0", kpi_fill, kpi_val_font),
        ("F", "H", "Total Bills Covered", f"=SUMIF({flag_rng},1,{bills_rng})", "#,##0", kpi_fill, kpi_val_font),
        ("I", last_col_ltr, amt_lbl, f"=SUMIF({flag_rng},1,{amt_rng})", "₹#,##0.00", kpi_accent_fill, kpi_accent_font),
    ]
    for c1, c2, lbl, formula, num_fmt, fill_st, v_font in kpis:
        ws.merge_cells(f"{c1}4:{c2}4")
        ws.merge_cells(f"{c1}5:{c2}5")
        ws[f"{c1}4"] = lbl
        ws[f"{c1}4"].font = kpi_lbl_font
        ws[f"{c1}4"].fill = fill_st
        ws[f"{c1}4"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{c1}5"] = formula
        ws[f"{c1}5"].font = v_font
        ws[f"{c1}5"].fill = fill_st
        ws[f"{c1}5"].number_format = num_fmt
        ws[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")

    start_row = 7
    for c_idx, col_name in enumerate(display_cols, start=1):
        cell = ws.cell(row=start_row, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[start_row].height = 22

    date_idx = display_cols.index("Payment Date")
    amt_indices = {display_cols.index("Total Ref Amount"), display_cols.index("Entry Amount")}

    for r_idx in range(1, n_rows + 1):
        excel_row = start_row + r_idx
        for offset, col_name in enumerate(display_cols):
            ds_col_ltr = get_column_letter(3 + offset)
            c_idx = offset + 1
            cell = ws.cell(
                row=excel_row,
                column=c_idx,
                value=f'=IFERROR(INDEX({ds_ref}!${ds_col_ltr}${r_start}:${ds_col_ltr}${r_end},MATCH({r_idx},{cnt_rng},0)),"")',
            )
            if offset == date_idx:
                cell.number_format = "dd/mm/yyyy"
            elif offset in amt_indices:
                cell.number_format = "#,##0.00"
            cell.border = thin_border

    data_rng = f"A{start_row + 1}:{last_col_ltr}{start_row + n_rows}"
    ws.conditional_formatting.add(
        data_rng,
        FormulaRule(formula=[f'$A{start_row + 1}<>""'], fill=row_tint_fill),
    )

    ws.freeze_panes = f"A{start_row + 1}"

    for c_idx, col_name in enumerate(display_cols, start=1):
        max_len = max(len(str(col_name)), 14)
        sample_max = out_df[col_name].astype(str).str.len().max()
        max_len = min(max(max_len, int(sample_max) + 3), 42)
        ws.column_dimensions[get_column_letter(c_idx)].width = max_len


def build_two_sheet_ref_excel(pay_ref_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    receipt_df = pay_ref_df[pay_ref_df["Flow"] == "Receipt (In)"].copy()
    payment_df = pay_ref_df[pay_ref_df["Flow"] == "Payment (Out)"].copy()
    write_single_ref_sheet_with_search(wb, "Receipt Reference", receipt_df, "_Receipt_Ref_Data", is_receipt=True)
    write_single_ref_sheet_with_search(wb, "Payment Reference", payment_df, "_Payment_Ref_Data", is_receipt=False)
    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# ---------- PAGE UI ----------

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
        bk_pay_ref = read_pay_ref_from_backup(direct_backup.getvalue())
        pay_ref_df = finalize_payment_references(bk_pay_ref)
        st.session_state["payment_ref_df"] = pay_ref_df

if pay_ref_df is None or pay_ref_df.empty:
    st.info(
        "Data dekhne ke liye ya toh left sidebar mein **Main Page** par apni files upload karein, "
        "ya yahin sidebar mein apni **Multi Ledger (.xlsx)** file upload karein."
    )
    st.stop()

st.download_button(
    label="⬇️ Download 2-Sheet Receipt & Payment Reference (.xlsx)",
    data=build_two_sheet_ref_excel(pay_ref_df),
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
