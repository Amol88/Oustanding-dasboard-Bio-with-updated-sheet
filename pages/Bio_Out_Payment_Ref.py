import io
import re
from datetime import date

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(
    page_title="Outstanding & Payment Ref Dashboard",
    page_icon="📊",
    layout="wide",
)

# ---------- HELPER FUNCTIONS ----------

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
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def parse_dates_safe(series: pd.Series) -> pd.Series:
    """ISO (YYYY-MM-DD) aur Indian (DD/MM/YYYY) dono date formats ko bina month/day swap kiye parse karta hai."""
    s = series.astype(str).str.strip()
    iso_mask = s.str.match(r"^\d{4}-\d{2}-\d{2}", na=False)
    res = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if iso_mask.any():
        res.loc[iso_mask] = pd.to_datetime(s.loc[iso_mask], errors="coerce")
    if (~iso_mask).any():
        res.loc[~iso_mask] = pd.to_datetime(s.loc[~iso_mask], dayfirst=True, errors="coerce")
    return res


def normalize_party_name(name: str) -> str:
    if pd.isna(name):
        return ""
    return re.sub(r"\s+", " ", str(name).strip().upper())


def normalize_bill_token(tok: str) -> str:
    tok = str(tok).strip().upper()
    if not tok or tok == "NAN":
        return ""
    if "-" in tok:
        p1, p2 = tok.split("-", 1)
        return f"{p1.strip()}-{p2.strip().lstrip('0') or '0'}"
    return tok.lstrip("0") or "0"


def normalize_bill_key(doc_type: str, number: str) -> str:
    t = str(doc_type).strip().upper() if pd.notna(doc_type) else ""
    n = str(number).strip().upper() if pd.notna(number) else ""
    if not t or not n or t == "NAN" or n == "NAN":
        return ""
    n_clean = n.lstrip("0") or "0"
    return f"{t}-{n_clean}"


def extract_paid_bills_from_ledger(ml_df: pd.DataFrame) -> pd.DataFrame:
    """
    Multi Ledger ke ICICI rows se Party-wise + Date-wise paid Bill No(s) nikalta hai,
    taaki Financial Year reset hone par ya doosri party ke same Bill No. se collision na ho.
    """
    empty_df = pd.DataFrame(columns=["Party_Norm", "Paid_Key", "Payment_Date"])
    if ml_df is None or ml_df.empty:
        return empty_df
    if "Particulars" not in ml_df.columns or "Narration" not in ml_df.columns:
        return empty_df

    df = ml_df.copy()
    is_hdr = (
        df["Type"].notna()
        & (df["Type"].astype(str).str.strip() != "")
        & df["Prefix"].isna()
        & df["Serial"].isna()
        & df["Date"].isna()
        & df["Particulars"].isna()
    )
    df["_Party_Raw"] = df["Type"].where(is_hdr).ffill().fillna("").astype(str).str.strip()
    df["_Party_Norm"] = df["_Party_Raw"].apply(normalize_party_name)
    df["_Pay_Date"] = parse_dates_safe(df["Date"]) if "Date" in df.columns else pd.NaT

    icici_mask = df["Particulars"].astype(str).str.contains("ICICI", case=False, na=False)
    icici_rows = df.loc[icici_mask, ["_Party_Norm", "_Pay_Date", "Narration"]]

    records = []
    for p_norm, pay_dt, narr in icici_rows.itertuples(index=False, name=None):
        if pd.isna(narr):
            continue
        clean = str(narr).replace("_x000D_", " ").replace("\r", " ").replace("\n", " ")
        match = re.search(r"Bill\s*No\(s\)\s*:\s*(.*)", clean, re.IGNORECASE)
        if not match:
            continue
        raw_part = match.group(1)
        tokens = [tok.strip().upper() for tok in re.split(r"[,;\s]+", raw_part) if tok.strip()]
        for tok in tokens:
            norm_k = normalize_bill_token(tok)
            if norm_k:
                records.append({
                    "Party_Norm": p_norm,
                    "Paid_Key": norm_k,
                    "Payment_Date": pay_dt,
                })

    if not records:
        return empty_df
    res = pd.DataFrame(records).drop_duplicates().reset_index(drop=True)
    return res


def merge_paid_bills(old_df: pd.DataFrame | None, new_df: pd.DataFrame | None) -> pd.DataFrame:
    empty_df = pd.DataFrame(columns=["Party_Norm", "Paid_Key", "Payment_Date"])
    frames = [d for d in [old_df, new_df] if d is not None and not d.empty]
    if not frames:
        return empty_df
    combined = pd.concat(frames, ignore_index=True)
    for col in ["Party_Norm", "Paid_Key", "Payment_Date"]:
        if col not in combined.columns:
            combined[col] = "" if col != "Payment_Date" else pd.NaT
    combined["Party_Norm"] = combined["Party_Norm"].fillna("").astype(str).apply(normalize_party_name)
    combined["Paid_Key"] = combined["Paid_Key"].fillna("").astype(str).apply(normalize_bill_token)
    combined["Payment_Date"] = parse_dates_safe(combined["Payment_Date"])
    combined = combined[combined["Paid_Key"] != ""].drop_duplicates().reset_index(drop=True)
    return combined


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


def get_last_financial_year(as_on: date) -> str:
    curr_start = as_on.year if as_on.month >= 4 else as_on.year - 1
    prev_start = curr_start - 1
    return f"{prev_start}-{str(prev_start + 1)[-2:]}"


def get_overdue_bucket(days: int) -> str:
    if pd.isna(days):
        return "0-30 Days"
    if days <= 30:
        return "0-30 Days"
    if days <= 45:
        return "31-45 Days"
    if days <= 90:
        return "46-90 Days"
    return "90+ Days"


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

    pay_df["Payment Date"] = parse_dates_safe(pay_df["Date"])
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
    df["Payment Date"] = parse_dates_safe(df["Payment Date"])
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


def merge_payment_references(old_df: pd.DataFrame | None, new_df: pd.DataFrame | None) -> pd.DataFrame:
    if old_df is None or old_df.empty:
        return finalize_payment_references(new_df) if new_df is not None else pd.DataFrame()
    if new_df is None or new_df.empty:
        return finalize_payment_references(old_df)

    combined = pd.concat([old_df, new_df], ignore_index=True)
    combined["Payment Date"] = parse_dates_safe(combined["Payment Date"])
    dedup_cols = [
        c for c in ["Payment Date", "Chq.No. / Payment Ref", "Party Name (Branch)", "Voucher Type", "Voucher Serial", "Bill No(s)"]
        if c in combined.columns
    ]
    combined = combined.drop_duplicates(subset=dedup_cols, keep="last")
    return finalize_payment_references(combined)


def merge_registers(old_df: pd.DataFrame | None, new_df: pd.DataFrame | None) -> pd.DataFrame:
    if old_df is None or old_df.empty:
        return new_df.copy() if new_df is not None else pd.DataFrame()
    if new_df is None or new_df.empty:
        return old_df.copy()

    def tag_invoice_keys(df: pd.DataFrame) -> pd.DataFrame:
        temp = df.copy()
        has_party = temp["Party Name"].notna() & (temp["Party Name"].astype(str).str.strip() != "")
        temp["_grp"] = has_party.cumsum()
        hdrs = temp[has_party].copy()
        prefix_col = hdrs["Prefix"].fillna("").str.strip().str.upper() if "Prefix" in hdrs.columns else ""
        party_col = hdrs["Party Name"].fillna("").astype(str).apply(normalize_party_name)
        hdrs["_inv_uid"] = (
            party_col
            + "|"
            + hdrs["Type"].fillna("").str.strip().str.upper()
            + "|"
            + prefix_col
            + "|"
            + hdrs["Serial"].fillna("").str.strip().str.upper()
        )
        grp_to_uid = dict(zip(hdrs["_grp"], hdrs["_inv_uid"]))
        temp["_inv_uid"] = temp["_grp"].map(grp_to_uid).fillna("")
        return temp

    old_t = tag_invoice_keys(old_df)
    new_t = tag_invoice_keys(new_df)

    existing_uids = set(old_t["_inv_uid"].dropna().unique()) - {""}
    new_only = new_t[~new_t["_inv_uid"].isin(existing_uids)].copy()

    merged = pd.concat(
        [old_t.drop(columns=["_grp", "_inv_uid"]), new_only.drop(columns=["_grp", "_inv_uid"])],
        ignore_index=True,
    )
    return merged


def read_master_backup(backup_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, bool]:
    xls = pd.ExcelFile(io.BytesIO(backup_bytes))
    sales_raw = pd.read_excel(xls, sheet_name="Sales_Raw", dtype=str) if "Sales_Raw" in xls.sheet_names else pd.DataFrame()
    purchase_raw = pd.read_excel(xls, sheet_name="Purchase_Raw", dtype=str) if "Purchase_Raw" in xls.sheet_names else pd.DataFrame()
    pay_ref_raw = pd.read_excel(xls, sheet_name="Payment_Ref_Raw") if "Payment_Ref_Raw" in xls.sheet_names else pd.DataFrame()

    legacy_backup = False
    paid_df = pd.DataFrame(columns=["Party_Norm", "Paid_Key", "Payment_Date"])
    if "Paid_Bills" in xls.sheet_names:
        pb_df = pd.read_excel(xls, sheet_name="Paid_Bills", dtype=str)
        if {"Party_Norm", "Paid_Key", "Payment_Date"}.issubset(pb_df.columns):
            paid_df = merge_paid_bills(pb_df, None)
        elif "Paid_Key" in pb_df.columns:
            legacy_backup = True
            pb_df["Party_Norm"] = ""
            pb_df["Payment_Date"] = pd.NaT
            paid_df = merge_paid_bills(pb_df[["Party_Norm", "Paid_Key", "Payment_Date"]], None)
    return sales_raw, purchase_raw, paid_df, pay_ref_raw, legacy_backup


def build_master_backup_bytes(
    sales_raw: pd.DataFrame,
    purchase_raw: pd.DataFrame,
    paid_df: pd.DataFrame,
    pay_ref_df: pd.DataFrame,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sales_raw.to_excel(writer, sheet_name="Sales_Raw", index=False)
        purchase_raw.to_excel(writer, sheet_name="Purchase_Raw", index=False)
        pb_export = paid_df.copy() if paid_df is not None else pd.DataFrame(columns=["Party_Norm", "Paid_Key", "Payment_Date"])
        if not pb_export.empty and "Payment_Date" in pb_export.columns:
            pb_export["Payment_Date"] = pd.to_datetime(pb_export["Payment_Date"], errors="coerce").dt.strftime("%Y-%m-%d")
        pb_export.to_excel(writer, sheet_name="Paid_Bills", index=False)
        if pay_ref_df is not None and not pay_ref_df.empty:
            pay_ref_df.to_excel(writer, sheet_name="Payment_Ref_Raw", index=False)
    buf.seek(0)
    return buf.getvalue()


def process_register_outstanding(
    reg_df: pd.DataFrame,
    paid_df: pd.DataFrame,
    as_on_date: date,
    is_purchase: bool = False,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    if reg_df is None or reg_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    main_df = reg_df.copy()

    party_col = "Party Name"
    has_party = main_df[party_col].notna() & (main_df[party_col].astype(str).str.strip() != "")
    main_df["_Invoice_Group"] = has_party.cumsum()

    valid_df = main_df[main_df["_Invoice_Group"] > 0].copy()
    inv_headers = valid_df[has_party[valid_df.index]].copy()

    inv_headers["Bill No"] = (
        inv_headers["Type"].fillna("").str.strip()
        + "-"
        + inv_headers["Serial"].fillna("").str.strip()
    )
    inv_headers["_Party_Norm"] = inv_headers[party_col].apply(normalize_party_name)

    date_col = "Bill.Date" if (is_purchase and "Bill.Date" in inv_headers.columns) else "Doc.Date"
    inv_headers["Invoice Date"] = parse_dates_safe(inv_headers[date_col])

    inv_headers["_Key_Serial"] = [
        normalize_bill_key(t, s)
        for t, s in zip(inv_headers["Type"].fillna(""), inv_headers["Serial"].fillna(""))
    ]
    if is_purchase and "Bill.No" in inv_headers.columns:
        inv_headers["_Key_BillNo"] = [
            normalize_bill_key(t, b)
            for t, b in zip(inv_headers["Type"].fillna(""), inv_headers["Bill.No"].fillna(""))
        ]
    else:
        inv_headers["_Key_BillNo"] = ""

    # Build Party-wise + Date-wise paid lookup map
    party_paid_map: dict[tuple[str, str], list] = {}
    legacy_global_keys: set[str] = set()
    if paid_df is not None and not paid_df.empty:
        for p_norm, p_key, p_dt in paid_df[["Party_Norm", "Paid_Key", "Payment_Date"]].itertuples(index=False, name=None):
            if p_norm:
                party_paid_map.setdefault((p_norm, p_key), []).append(p_dt)
            else:
                legacy_global_keys.add(p_key)
        for k in party_paid_map:
            valid_dts = sorted([d for d in party_paid_map[k] if pd.notna(d)])
            has_nat = any(pd.isna(d) for d in party_paid_map[k])
            party_paid_map[k] = valid_dts + ([pd.NaT] if has_nat else [])

    # Count how many times each (Party, Key) appears (e.g. same party getting same Bill No in 2 different FYs)
    serial_counts = inv_headers.groupby(["_Party_Norm", "_Key_Serial"]).size().to_dict()
    billno_counts = (
        inv_headers.groupby(["_Party_Norm", "_Key_BillNo"]).size().to_dict()
        if is_purchase
        else {}
    )
    consumed_payments: dict[tuple[str, str], set[int]] = {}

    # Match oldest invoices first (FIFO) so a single payment can never settle two different years' bills
    inv_order = inv_headers.sort_values(by=["Invoice Date", "_Invoice_Group"], ascending=[True, True]).index
    paid_status_by_idx: dict[int, bool] = {}

    for idx in inv_order:
        p_norm = inv_headers.at[idx, "_Party_Norm"]
        inv_dt = inv_headers.at[idx, "Invoice Date"]
        ks = inv_headers.at[idx, "_Key_Serial"]
        kb = inv_headers.at[idx, "_Key_BillNo"]

        candidate_keys = [k for k in [ks, kb] if k]
        matched = False

        for k in candidate_keys:
            pk = (p_norm, k)
            pay_dates = party_paid_map.get(pk, [])
            if pay_dates:
                is_multi_fy_dup = (
                    serial_counts.get(pk, 0) > 1
                    or (is_purchase and billno_counts.get(pk, 0) > 1)
                )
                used_set = consumed_payments.get(pk, set())
                for p_i, pd_dt in enumerate(pay_dates):
                    if is_multi_fy_dup and p_i in used_set:
                        continue
                    if pd.isna(inv_dt) or pd.isna(pd_dt) or pd_dt >= (inv_dt - pd.Timedelta(days=30)):
                        matched = True
                        if is_multi_fy_dup:
                            consumed_payments.setdefault(pk, set()).add(p_i)
                        break
            elif k in legacy_global_keys:
                matched = True

            if matched:
                break

        paid_status_by_idx[idx] = matched

    inv_headers["Payment Status"] = [
        "Paid" if paid_status_by_idx.get(i, False) else "Outstanding"
        for i in inv_headers.index
    ]
    out_df = inv_headers[inv_headers["Payment Status"] == "Outstanding"].copy()

    out_df["Financial Year"] = out_df["Invoice Date"].apply(get_financial_year)
    out_df["Invoice Value"] = pd.to_numeric(out_df.get("Invoice Value", 0), errors="coerce").fillna(0.0)

    if (out_df["Invoice Value"] == 0).any() and "Item Value" in valid_df.columns:
        valid_df["_item_val_num"] = pd.to_numeric(valid_df["Item Value"], errors="coerce").fillna(0.0)
        grp_sums = valid_df.groupby("_Invoice_Group")["_item_val_num"].sum()
        zero_mask = out_df["Invoice Value"] == 0
        out_df.loc[zero_mask, "Invoice Value"] = out_df.loc[zero_mask, "_Invoice_Group"].map(grp_sums).fillna(0.0)

    as_on_ts = pd.Timestamp(as_on_date)
    out_df["Overdue Days"] = (as_on_ts - out_df["Invoice Date"]).dt.days.fillna(0).astype(int)
    out_df["Overdue Bucket"] = out_df["Overdue Days"].apply(get_overdue_bucket)

    out_df["Party Name (Branch)"] = out_df["Party Name"].astype(str).str.strip()
    out_df["Party Group"] = out_df["Party Name (Branch)"].apply(extract_parent_party)

    keep_cols = [
        "Party Group",
        "Party Name (Branch)",
        "Financial Year",
        "Type",
        "Serial",
        "Bill No",
    ]
    if is_purchase and "Bill.No" in out_df.columns:
        keep_cols.append("Bill.No")
    keep_cols += [
        "Invoice Date",
        "City",
        "State",
        "Invoice Value",
        "Overdue Days",
        "Overdue Bucket",
    ]
    keep_cols = [c for c in keep_cols if c in out_df.columns]
    out_df = out_df[keep_cols].sort_values(
        by=["Party Group", "Party Name (Branch)", "Overdue Days"],
        ascending=[True, True, False],
    ).reset_index(drop=True)

    main_clean = main_df.drop(columns=["_Invoice_Group"])
    return main_clean, out_df


# ---------- CLEAN EXCEL CHART HELPER ----------

def make_clean_bar_chart(
    chart_type: str,
    title: str,
    data_ref: Reference,
    cats_ref: Reference,
    bar_hex: str,
    width: float,
    height: float,
) -> BarChart:
    ch = BarChart()
    ch.type = chart_type
    ch.grouping = "clustered"
    ch.title = title
    ch.title.overlay = False
    ch.legend = None
    ch.plot_vis_only = False
    ch.varyColors = False

    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)

    if ch.series:
        ch.series[0].graphicalProperties.solidFill = bar_hex
        ch.series[0].graphicalProperties.line.solidFill = bar_hex

    dl = DataLabelList()
    dl.showVal = True
    dl.showSerName = False
    dl.showCatName = False
    dl.showPercent = False
    dl.showLegendKey = False
    ch.dataLabels = dl

    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.x_axis.tickLblPos = "low"
    ch.y_axis.majorGridlines = None
    ch.x_axis.majorGridlines = None

    ch.width = width
    ch.height = height
    return ch


# ---------- EXCEL WRITERS (6 SHEETS) ----------

def write_raw_sheet(wb: Workbook, title: str, df: pd.DataFrame):
    ws = wb.create_sheet(title=title)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=10)

    for c_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=None if pd.isna(val) else val)

    ws.freeze_panes = "A2"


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


def write_payment_and_receipt_sheets(wb: Workbook, pay_ref_df: pd.DataFrame):
    if pay_ref_df is None or pay_ref_df.empty:
        receipt_df = pd.DataFrame()
        payment_df = pd.DataFrame()
    else:
        receipt_df = pay_ref_df[pay_ref_df["Flow"] == "Receipt (In)"].copy()
        payment_df = pay_ref_df[pay_ref_df["Flow"] == "Payment (Out)"].copy()

    write_single_ref_sheet_with_search(wb, "Receipt Reference", receipt_df, "_Receipt_Ref_Data", is_receipt=True)
    write_single_ref_sheet_with_search(wb, "Payment Reference", payment_df, "_Payment_Ref_Data", is_receipt=False)


def write_outstanding_dashboard_sheet(
    wb: Workbook,
    title: str,
    df: pd.DataFrame,
    data_sheet_name: str,
    last_fy: str,
):
    ws = wb.create_sheet(title=title)
    ws.views.sheetView[0].showGridLines = False

    ds = wb.create_sheet(title=data_sheet_name)
    ds.sheet_state = "hidden"

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 27
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 3

    banner_fill = PatternFill("solid", fgColor="1F4E78")
    banner_font = Font(bold=True, size=15, color="FFFFFF")
    panel_fill = PatternFill("solid", fgColor="F2F5F9")
    filter_hdr_fill = PatternFill("solid", fgColor="1F4E78")
    filter_hdr_font = Font(bold=True, size=11, color="FFFFFF")
    filter_lbl_font = Font(bold=True, size=9, color="1F4E78")
    search_fill = PatternFill("solid", fgColor="FFFBEB")
    dropdown_fill = PatternFill("solid", fgColor="FFFFFF")
    dropdown_font = Font(bold=True, size=10, color="000000")
    mode_fill = PatternFill("solid", fgColor="E2E8F0")
    mode_font = Font(bold=True, size=9, color="1F4E78")
    kpi_label_font = Font(bold=True, size=9, color="595959")
    kpi_val_font = Font(bold=True, size=13, color="1F4E78")
    kpi_amber_font = Font(bold=True, size=13, color="B45309")
    kpi_red_font = Font(bold=True, size=13, color="C00000")
    kpi_fill = PatternFill("solid", fgColor="EDF2F8")
    kpi_amber_fill = PatternFill("solid", fgColor="FEF3C7")
    kpi_red_fill = PatternFill("solid", fgColor="FCE4D6")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    amber_fill = PatternFill("solid", fgColor="FEF3C7")
    amber_font = Font(bold=True, color="B45309")
    red_fill = PatternFill("solid", fgColor="FCE4D6")
    red_font = Font(bold=True, color="C00000")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    box_border = Border(
        left=Side(style="medium", color="1F4E78"),
        right=Side(style="medium", color="1F4E78"),
        top=Side(style="medium", color="1F4E78"),
        bottom=Side(style="medium", color="1F4E78"),
    )
    search_border = Border(
        left=Side(style="medium", color="D97706"),
        right=Side(style="medium", color="D97706"),
        top=Side(style="medium", color="D97706"),
        bottom=Side(style="medium", color="D97706"),
    )
    kpi_sep_border = Border(
        left=Side(style="thick", color="FFFFFF"),
        right=Side(style="thick", color="FFFFFF"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    col_start = 5
    last_tbl_idx = col_start + max(len(df.columns) - 1, 11)
    last_tbl_ltr = get_column_letter(last_tbl_idx)

    ws.merge_cells(f"E1:{last_tbl_ltr}2")
    ws["E1"] = f"  {title} Dashboard"
    ws["E1"].fill = banner_fill
    ws["E1"].font = banner_font
    ws["E1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 18
    ws.row_dimensions[2].height = 18

    for r in range(1, 39):
        for c in range(1, 4):
            ws.cell(row=r, column=c).fill = panel_fill

    ws.merge_cells("B2:C2")
    ws["B2"] = "SEARCH & MULTI-FILTERS"
    ws["B2"].fill = filter_hdr_fill
    ws["B2"].font = filter_hdr_font
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("B4:C4")
    ws["B4"] = "🔍 Quick Search (Party / Branch)"
    ws["B4"].font = Font(bold=True, size=9, color="B45309")
    ws.merge_cells("B5:C5")
    ws["B5"] = None
    ws["B5"].fill = search_fill
    ws["B5"].font = dropdown_font
    ws["B5"].border = search_border
    ws["B5"].alignment = Alignment(horizontal="left", vertical="center")

    def setup_filter_block(header_row: int, label_text: str, slot_rows: list):
        ws[f"B{header_row}"] = label_text
        ws[f"B{header_row}"].font = filter_lbl_font
        ws[f"C{header_row}"] = "Include"
        ws[f"C{header_row}"].fill = mode_fill
        ws[f"C{header_row}"].font = mode_font
        ws[f"C{header_row}"].border = thin_border
        ws[f"C{header_row}"].alignment = Alignment(horizontal="center", vertical="center")

        for idx, r_num in enumerate(slot_rows):
            cell = ws[f"B{r_num}"]
            cell.value = "All" if idx == 0 else None
            cell.fill = dropdown_fill
            cell.font = dropdown_font
            cell.border = box_border
            cell.alignment = Alignment(horizontal="left", vertical="center")

    setup_filter_block(7, "1. Party / Company Group", [8, 9, 10, 11, 12])
    setup_filter_block(14, "2. Branch / Sub-Party", [15, 16, 17, 18, 19])
    setup_filter_block(21, "3. Overdue Days Bucket", [22, 23, 24, 25, 26])
    setup_filter_block(28, "4. Financial Year", [29, 30, 31])

    ws["B33"] = "How to use:"
    ws["B33"].font = Font(bold=True, size=8, color="1F4E78")
    ws["B34"] = "• Search box mein naam type karein."
    ws["B34"].font = Font(italic=True, size=8, color="595959")
    ws["B35"] = "• Multi-select ke liye alag boxes"
    ws["B35"].font = Font(italic=True, size=8, color="595959")
    ws["B36"] = "  mein options chunein."
    ws["B36"].font = Font(italic=True, size=8, color="595959")
    ws["B37"] = "• Deselect ke liye 'Exclude' chunein."
    ws["B37"].font = Font(italic=True, size=8, color="595959")

    if len(df) == 0:
        ws["E4"] = "Koi pending invoice nahi hai."
        return

    ds["A1"] = "Match_Flag"
    ds["B1"] = 0
    for idx, col_name in enumerate(df.columns, start=3):
        ds.cell(row=1, column=idx, value=col_name)

    grp_ds_ltr = get_column_letter(3 + df.columns.get_loc("Party Group"))
    br_ds_ltr = get_column_letter(3 + df.columns.get_loc("Party Name (Branch)"))
    fy_ds_ltr = get_column_letter(3 + df.columns.get_loc("Financial Year"))
    amt_ds_ltr = get_column_letter(3 + df.columns.get_loc("Invoice Value"))
    days_ds_ltr = get_column_letter(3 + df.columns.get_loc("Overdue Days"))
    bkt_ds_ltr = get_column_letter(3 + df.columns.get_loc("Overdue Bucket"))

    sh_ref = f"'{title}'"
    ds_ref = f"'{data_sheet_name}'"

    n_rows = len(df)
    r_start = 2
    r_end = n_rows + 1

    for i, row in enumerate(df.itertuples(index=False, name=None), start=2):
        cond_search = (
            f'IF(TRIM({sh_ref}!$B$5)="",TRUE,'
            f'OR(ISNUMBER(SEARCH({sh_ref}!$B$5,{grp_ds_ltr}{i})),'
            f'ISNUMBER(SEARCH({sh_ref}!$B$5,{br_ds_ltr}{i}))))'
        )
        cond_grp = (
            f'IF(COUNTIFS({sh_ref}!$B$8:$B$12,"<>",{sh_ref}!$B$8:$B$12,"<>All")=0,TRUE,'
            f'IF({sh_ref}!$C$7="Exclude",'
            f'COUNTIF({sh_ref}!$B$8:$B$12,{grp_ds_ltr}{i})=0,'
            f'COUNTIF({sh_ref}!$B$8:$B$12,{grp_ds_ltr}{i})>0))'
        )
        cond_br = (
            f'IF(COUNTIFS({sh_ref}!$B$15:$B$19,"<>",{sh_ref}!$B$15:$B$19,"<>All")=0,TRUE,'
            f'IF({sh_ref}!$C$14="Exclude",'
            f'COUNTIF({sh_ref}!$B$15:$B$19,{br_ds_ltr}{i})=0,'
            f'COUNTIF({sh_ref}!$B$15:$B$19,{br_ds_ltr}{i})>0))'
        )
        cond_bkt = (
            f'IF(COUNTIFS({sh_ref}!$B$22:$B$26,"<>",{sh_ref}!$B$22:$B$26,"<>All")=0,TRUE,'
            f'IF({sh_ref}!$C$21="Exclude",'
            f'COUNTIF({sh_ref}!$B$22:$B$26,{bkt_ds_ltr}{i})=0,'
            f'COUNTIF({sh_ref}!$B$22:$B$26,{bkt_ds_ltr}{i})>0))'
        )
        cond_fy = (
            f'IF(COUNTIFS({sh_ref}!$B$29:$B$31,"<>",{sh_ref}!$B$29:$B$31,"<>All")=0,TRUE,'
            f'IF({sh_ref}!$C$28="Exclude",'
            f'COUNTIF({sh_ref}!$B$29:$B$31,{fy_ds_ltr}{i})=0,'
            f'COUNTIF({sh_ref}!$B$29:$B$31,{fy_ds_ltr}{i})>0))'
        )
        ds.cell(
            row=i,
            column=1,
            value=f"=IF(AND({cond_search},{cond_grp},{cond_br},{cond_bkt},{cond_fy}),1,0)",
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
    grp_rng = f"{ds_ref}!${grp_ds_ltr}${r_start}:${grp_ds_ltr}${r_end}"
    br_rng = f"{ds_ref}!${br_ds_ltr}${r_start}:${br_ds_ltr}${r_end}"
    fy_rng = f"{ds_ref}!${fy_ds_ltr}${r_start}:${fy_ds_ltr}${r_end}"
    amt_rng = f"{ds_ref}!${amt_ds_ltr}${r_start}:${amt_ds_ltr}${r_end}"
    day_rng = f"{ds_ref}!${days_ds_ltr}${r_start}:${days_ds_ltr}${r_end}"
    bkt_rng = f"{ds_ref}!${bkt_ds_ltr}${r_start}:${bkt_ds_ltr}${r_end}"

    kpi_specs = [
        ("E", "E", "Total Outstanding (₹)",
         f"=SUMIF({flag_rng},1,{amt_rng})",
         "₹#,##0.00", kpi_fill, kpi_val_font),
        ("F", "F", "46-90 Days Overdue (₹)",
         f'=SUMIFS({amt_rng},{flag_rng},1,{bkt_rng},"46-90 Days")',
         "₹#,##0.00", kpi_amber_fill, kpi_amber_font),
        ("G", "I", "90+ Days Overdue (₹)",
         f'=SUMIFS({amt_rng},{flag_rng},1,{bkt_rng},"90+ Days")',
         "₹#,##0.00", kpi_red_fill, kpi_red_font),
        ("J", "L", "Avg Overdue Days",
         f"=IFERROR(AVERAGEIF({flag_rng},1,{day_rng}),0)",
         '0" Days"', kpi_fill, kpi_val_font),
        ("M", last_tbl_ltr, "Pending Invoices",
         f"=COUNTIF({flag_rng},1)",
         "#,##0", kpi_fill, kpi_val_font),
    ]
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 26
    for c1, c2, lbl, formula, num_fmt, fill_st, val_font in kpi_specs:
        if c1 != c2:
            ws.merge_cells(f"{c1}4:{c2}4")
            ws.merge_cells(f"{c1}5:{c2}5")
        ws[f"{c1}4"] = lbl
        ws[f"{c1}4"].font = kpi_label_font
        ws[f"{c1}4"].fill = fill_st
        ws[f"{c1}4"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{c1}4"].border = kpi_sep_border

        ws[f"{c1}5"] = formula
        ws[f"{c1}5"].font = val_font
        ws[f"{c1}5"].fill = fill_st
        ws[f"{c1}5"].number_format = num_fmt
        ws[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{c1}5"].border = kpi_sep_border

    groups_list = ["All"] + sorted(df["Party Group"].dropna().unique().tolist())
    for idx, val in enumerate(groups_list, start=1):
        ds[f"T{idx}"] = val
    dv_grp = DataValidation(
        type="list", formula1=f"={ds_ref}!$T$1:$T${len(groups_list)}", allow_blank=True, errorStyle="information"
    )
    ws.add_data_validation(dv_grp)
    dv_grp.add("B8:B12")

    branches_list = ["All"] + sorted(df["Party Name (Branch)"].dropna().unique().tolist())
    for idx, val in enumerate(branches_list, start=1):
        ds[f"U{idx}"] = val
    dv_br = DataValidation(
        type="list", formula1=f"={ds_ref}!$U$1:$U${len(branches_list)}", allow_blank=True, errorStyle="information"
    )
    ws.add_data_validation(dv_br)
    dv_br.add("B15:B19")

    buckets_dd = ["All", "0-30 Days", "31-45 Days", "46-90 Days", "90+ Days"]
    for idx, val in enumerate(buckets_dd, start=1):
        ds[f"V{idx}"] = val
    dv_bkt = DataValidation(
        type="list", formula1=f"={ds_ref}!$V$1:$V${len(buckets_dd)}", allow_blank=True, errorStyle="information"
    )
    ws.add_data_validation(dv_bkt)
    dv_bkt.add("B22:B26")

    fy_list = ["All"] + sorted(df["Financial Year"].dropna().unique().tolist())
    for idx, val in enumerate(fy_list, start=1):
        ds[f"W{idx}"] = val
    dv_fy = DataValidation(
        type="list", formula1=f"={ds_ref}!$W$1:$W${len(fy_list)}", allow_blank=True, errorStyle="information"
    )
    ws.add_data_validation(dv_fy)
    dv_fy.add("B29:B31")

    ds["X1"] = "Include"
    ds["X2"] = "Exclude"
    dv_mode = DataValidation(type="list", formula1=f"={ds_ref}!$X$1:$X$2", allow_blank=False)
    ws.add_data_validation(dv_mode)
    for cell_ref in ["C7", "C14", "C21", "C28"]:
        dv_mode.add(cell_ref)

    ds["Y1"] = "Overdue Bucket"
    ds["Z1"] = "Outstanding"
    for i, b_name in enumerate(["0-30 Days", "31-45 Days", "46-90 Days", "90+ Days"], start=2):
        ds[f"Y{i}"] = b_name
        ds[f"Z{i}"] = f"=SUMIFS({amt_rng},{flag_rng},1,{bkt_rng},Y{i})"
        ds[f"Z{i}"].number_format = "#,##0"

    ds["AA1"] = "Party Group"
    ds["AB1"] = "Outstanding"
    top10_groups = (
        df.groupby("Party Group")["Invoice Value"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .index.tolist()
    )
    for i, grp_name in enumerate(top10_groups, start=2):
        ds[f"AA{i}"] = grp_name
        ds[f"AB{i}"] = f"=SUMIFS({amt_rng},{flag_rng},1,{grp_rng},AA{i})"
        ds[f"AB{i}"].number_format = "#,##0"

    ds["AC1"] = "Branch"
    ds["AD1"] = "Outstanding"
    top10_branches = (
        df.groupby("Party Name (Branch)")["Invoice Value"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .index.tolist()
    )
    for i, br_name in enumerate(top10_branches, start=2):
        ds[f"AC{i}"] = br_name[:28] + ("..." if len(br_name) > 28 else "")
        ds[f"AE{i}"] = br_name
        ds[f"AD{i}"] = f"=SUMIFS({amt_rng},{flag_rng},1,{br_rng},AE{i})"
        ds[f"AD{i}"].number_format = "#,##0"

    ds["AF1"] = "Party Group"
    ds["AG1"] = f"FY {last_fy} Pending"
    last_fy_df = df[df["Financial Year"] == last_fy]
    top10_last_fy = (
        last_fy_df.groupby("Party Group")["Invoice Value"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .index.tolist()
    )
    for i, grp_name in enumerate(top10_last_fy, start=2):
        ds[f"AF{i}"] = grp_name
        ds[f"AG{i}"] = f'=SUMIFS({amt_rng},{flag_rng},1,{fy_rng},"{last_fy}",{grp_rng},AF{i})'
        ds[f"AG{i}"].number_format = "#,##0"

    ch1 = make_clean_bar_chart(
        chart_type="col",
        title="Overdue Bucket-wise Outstanding (₹)",
        data_ref=Reference(ds, min_col=26, min_row=1, max_row=5),
        cats_ref=Reference(ds, min_col=25, min_row=2, max_row=5),
        bar_hex="1F4E78",
        width=14.0,
        height=8.8,
    )
    ws.add_chart(ch1, "E7")

    if top10_groups:
        max_r2 = 1 + len(top10_groups)
        ch2 = make_clean_bar_chart(
            chart_type="bar",
            title="Top 10 Parties by Outstanding (₹)",
            data_ref=Reference(ds, min_col=28, min_row=1, max_row=max_r2),
            cats_ref=Reference(ds, min_col=27, min_row=2, max_row=max_r2),
            bar_hex="0F766E",
            width=15.5,
            height=8.8,
        )
        ws.add_chart(ch2, "I7")

    if top10_branches:
        max_r3 = 1 + len(top10_branches)
        ch3 = make_clean_bar_chart(
            chart_type="bar",
            title="Top 10 Pending Branches (₹)",
            data_ref=Reference(ds, min_col=30, min_row=1, max_row=max_r3),
            cats_ref=Reference(ds, min_col=29, min_row=2, max_row=max_r3),
            bar_hex="4338CA",
            width=14.0,
            height=8.8,
        )
        ws.add_chart(ch3, "E25")

    if top10_last_fy:
        max_r4 = 1 + len(top10_last_fy)
        ch4 = make_clean_bar_chart(
            chart_type="bar",
            title=f"Last FY ({last_fy}) Pending by Party (₹)",
            data_ref=Reference(ds, min_col=33, min_row=1, max_row=max_r4),
            cats_ref=Reference(ds, min_col=32, min_row=2, max_row=max_r4),
            bar_hex="B91C1C",
            width=15.5,
            height=8.8,
        )
        ws.add_chart(ch4, "I25")

    start_row = 43
    for offset, col_name in enumerate(df.columns):
        c_idx = col_start + offset
        cell = ws.cell(row=start_row, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    amt_col_offset = df.columns.get_loc("Invoice Value")
    date_col_offset = df.columns.get_loc("Invoice Date")
    bkt_tbl_ltr = get_column_letter(col_start + df.columns.get_loc("Overdue Bucket"))
    first_tbl_ltr = get_column_letter(col_start)

    for r_idx in range(1, n_rows + 1):
        excel_row = start_row + r_idx
        for offset, col_name in enumerate(df.columns):
            ds_col_ltr = get_column_letter(3 + offset)
            c_idx = col_start + offset
            cell = ws.cell(
                row=excel_row,
                column=c_idx,
                value=f'=IFERROR(INDEX({ds_ref}!${ds_col_ltr}${r_start}:${ds_col_ltr}${r_end},MATCH({r_idx},{cnt_rng},0)),"")',
            )
            if offset == amt_col_offset:
                cell.number_format = "#,##0.00"
            elif offset == date_col_offset:
                cell.number_format = "dd/mm/yyyy"
            cell.border = thin_border

    tbl_data_rng = f"{first_tbl_ltr}{start_row + 1}:{last_tbl_ltr}{start_row + n_rows}"
    ws.conditional_formatting.add(
        tbl_data_rng,
        FormulaRule(formula=[f'${bkt_tbl_ltr}{start_row + 1}="90+ Days"'], fill=red_fill, font=red_font),
    )
    ws.conditional_formatting.add(
        tbl_data_rng,
        FormulaRule(formula=[f'${bkt_tbl_ltr}{start_row + 1}="46-90 Days"'], fill=amber_fill, font=amber_font),
    )

    for offset, col_name in enumerate(df.columns):
        c_idx = col_start + offset
        min_w = 24 if offset == 0 else 12
        max_len = max(len(str(col_name)), min_w)
        sample_max = df[col_name].astype(str).str.len().max()
        max_len = min(max(max_len, int(sample_max) + 3), 36)
        ws.column_dimensions[get_column_letter(c_idx)].width = max_len


def build_excel_workbook(
    sales_main: pd.DataFrame,
    purchase_main: pd.DataFrame,
    sales_out: pd.DataFrame,
    purchase_out: pd.DataFrame,
    pay_ref_df: pd.DataFrame,
    last_fy: str,
) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    write_raw_sheet(wb, "Sales Main Sheet", sales_main)
    write_raw_sheet(wb, "Purchase Main Sheet", purchase_main)
    write_outstanding_dashboard_sheet(wb, "Sales Outstanding", sales_out, "_Sales_Data", last_fy)
    write_outstanding_dashboard_sheet(wb, "Purchase Outstanding", purchase_out, "_Purchase_Data", last_fy)
    write_payment_and_receipt_sheets(wb, pay_ref_df)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# ---------- INTERACTIVE STREAMLIT DASHBOARD RENDERERS ----------

def render_outstanding_tab(df: pd.DataFrame, key_prefix: str, label: str, last_fy: str):
    if df.empty:
        st.success(f"Koi {label} pending nahi hai!")
        return

    slicer_col, main_col = st.columns([1.2, 3.8], gap="large")

    with slicer_col:
        st.markdown("### 🎛️ Search & Multi-Select")

        search_txt = st.text_input(
            "🔍 Quick Search (Party / Branch / Bill No)",
            value="",
            key=f"{key_prefix}_search",
            placeholder="e.g. Cipla, Goa, ISS-0633...",
        ).strip()

        all_groups = sorted(df["Party Group"].dropna().unique().tolist())
        selected_groups = st.multiselect(
            "1. Party / Company Group (Khali = All)",
            options=all_groups,
            default=[],
            key=f"{key_prefix}_groups",
            help="Type karke search karein ya dropdown se multiple select karein.",
        )

        group_df = df if not selected_groups else df[df["Party Group"].isin(selected_groups)]

        available_branches = sorted(group_df["Party Name (Branch)"].dropna().unique().tolist())
        default_branches = available_branches if selected_groups else []
        selected_branches = st.multiselect(
            "2. Branches / Sub-Parties (Khali = All)",
            options=available_branches,
            default=default_branches,
            key=f"{key_prefix}_branches_{'_'.join(selected_groups)}",
            help="Company select karte hi uski branches aa jayengi; kisi ko bhi deselect karein.",
        )

        bucket_options = ["0-30 Days", "31-45 Days", "46-90 Days", "90+ Days"]
        selected_buckets = st.multiselect(
            "3. Overdue Days Bucket (Khali = All)",
            options=bucket_options,
            default=[],
            key=f"{key_prefix}_buckets",
        )

        all_fys = sorted(df["Financial Year"].dropna().unique().tolist())
        selected_fys = st.multiselect(
            "4. Financial Year (Khali = All)",
            options=all_fys,
            default=[],
            key=f"{key_prefix}_fys",
        )

    filtered = group_df.copy()
    if search_txt:
        mask = (
            filtered["Party Group"].astype(str).str.contains(search_txt, case=False, na=False)
            | filtered["Party Name (Branch)"].astype(str).str.contains(search_txt, case=False, na=False)
            | filtered["Bill No"].astype(str).str.contains(search_txt, case=False, na=False)
        )
        filtered = filtered[mask]
    if selected_branches:
        filtered = filtered[filtered["Party Name (Branch)"].isin(selected_branches)]
    if selected_buckets:
        filtered = filtered[filtered["Overdue Bucket"].isin(selected_buckets)]
    if selected_fys:
        filtered = filtered[filtered["Financial Year"].isin(selected_fys)]

    with main_col:
        total_amt = filtered["Invoice Value"].sum()
        total_bills = len(filtered)
        amt_46_90 = filtered.loc[filtered["Overdue Bucket"] == "46-90 Days", "Invoice Value"].sum()
        amt_90_plus = filtered.loc[filtered["Overdue Bucket"] == "90+ Days", "Invoice Value"].sum()
        avg_days = int(filtered["Overdue Days"].mean()) if total_bills > 0 else 0

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Total Outstanding", f"₹{total_amt:,.2f}")
        k2.metric("46-90 Days Overdue", f"₹{amt_46_90:,.2f}")
        k3.metric("90+ Days Overdue", f"₹{amt_90_plus:,.2f}")
        k4.metric("Avg Overdue Days", f"{avg_days} Days")
        k5.metric("Pending Invoices", f"{total_bills:,}")

        c1, c2 = st.columns(2)
        with c1:
            bucket_order = ["0-30 Days", "31-45 Days", "46-90 Days", "90+ Days"]
            b_sum = filtered.groupby("Overdue Bucket", as_index=False)["Invoice Value"].sum()
            b_sum["Overdue Bucket"] = pd.Categorical(
                b_sum["Overdue Bucket"], categories=bucket_order, ordered=True
            )
            b_sum = b_sum.sort_values("Overdue Bucket")
            fig_b = px.bar(
                b_sum,
                x="Overdue Bucket",
                y="Invoice Value",
                title="Overdue Bucket-wise Outstanding (₹)",
                text_auto=".2s",
                color="Overdue Bucket",
                color_discrete_map={
                    "0-30 Days": "#2E7D32",
                    "31-45 Days": "#F9A825",
                    "46-90 Days": "#EF6C00",
                    "90+ Days": "#C62828",
                },
            )
            fig_b.update_layout(showlegend=False, height=320)
            st.plotly_chart(fig_b, use_container_width=True)

        with c2:
            top_grp = (
                filtered.groupby("Party Group", as_index=False)["Invoice Value"]
                .sum()
                .sort_values("Invoice Value", ascending=False)
                .head(10)
            )
            fig_g = px.bar(
                top_grp,
                x="Invoice Value",
                y="Party Group",
                orientation="h",
                title="Top 10 Parties by Outstanding (₹)",
                text_auto=".2s",
                color_discrete_sequence=["#0F766E"],
            )
            fig_g.update_layout(yaxis={"categoryorder": "total ascending"}, height=320)
            st.plotly_chart(fig_g, use_container_width=True)

        c3, c4 = st.columns(2)
        with c3:
            top_br = (
                filtered.groupby("Party Name (Branch)", as_index=False)["Invoice Value"]
                .sum()
                .sort_values("Invoice Value", ascending=False)
                .head(10)
            )
            fig_p = px.bar(
                top_br,
                x="Invoice Value",
                y="Party Name (Branch)",
                orientation="h",
                title="Top 10 Pending Branches (₹)",
                text_auto=".2s",
                color_discrete_sequence=["#4338CA"],
            )
            fig_p.update_layout(yaxis={"categoryorder": "total ascending"}, height=320)
            st.plotly_chart(fig_p, use_container_width=True)

        with c4:
            last_fy_filtered = filtered[filtered["Financial Year"] == last_fy]
            top_last_fy = (
                last_fy_filtered.groupby("Party Group", as_index=False)["Invoice Value"]
                .sum()
                .sort_values("Invoice Value", ascending=False)
                .head(10)
            )
            if not top_last_fy.empty:
                fig_lfy = px.bar(
                    top_last_fy,
                    x="Invoice Value",
                    y="Party Group",
                    orientation="h",
                    title=f"Last FY ({last_fy}) Pending by Party (₹)",
                    text_auto=".2s",
                    color_discrete_sequence=["#B91C1C"],
                )
                fig_lfy.update_layout(yaxis={"categoryorder": "total ascending"}, height=320)
                st.plotly_chart(fig_lfy, use_container_width=True)
            else:
                st.info(f"Selected filters mein Last FY ({last_fy}) ka koi pending invoice nahi hai.")

        def highlight_overdue(row):
            if row["Overdue Bucket"] == "90+ Days":
                return ["background-color: #FCE4D6; color: #C00000; font-weight: bold"] * len(row)
            if row["Overdue Bucket"] == "46-90 Days":
                return ["background-color: #FEF3C7; color: #B45309; font-weight: bold"] * len(row)
            return [""] * len(row)

        display_df = filtered.copy()
        display_df["Invoice Date"] = display_df["Invoice Date"].dt.strftime("%d/%m/%Y")

        st.dataframe(
            display_df.style.apply(highlight_overdue, axis=1).format({"Invoice Value": "₹{:,.2f}"}),
            use_container_width=True,
            height=420,
        )


def render_ref_tab(df: pd.DataFrame, key_prefix: str, label: str):
    if df is None or df.empty:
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


# ---------- MAIN APP UI (SINGLE FILE) ----------

st.title("📊 Sales, Purchase Outstanding & Payment Ref Dashboard")

with st.sidebar:
    st.header("1. Previous Master Backup (Optional)")
    backup_file = st.file_uploader(
        "Master Data Backup (.xlsx)",
        type=["xlsx"],
        help="Agar aapke paas pichli baar ka Master Backup hai toh yahan upload karein, fir neeche sirf naya data daalein.",
    )

    st.divider()
    st.header("2. Upload New / Full Excel Files")
    ml_file = st.file_uploader("Multi Ledger Sheet (.xlsx)", type=["xlsx", "xls"])
    pur_file = st.file_uploader("Purchase Record Sheet (.xlsx)", type=["xlsx", "xls"])
    sal_file = st.file_uploader("Sales Record Sheet (.xlsx)", type=["xlsx", "xls"])

    st.divider()
    as_on_date = st.date_input("As-On Date (Overdue calculate karne ke liye)", value=date.today())

if not backup_file and not (ml_file and pur_file and sal_file):
    st.info(
        "Pehli baar teeno files (**Multi Ledger, Purchase, Sales**) upload karein. "
        "Agli baar sirf **Master Data Backup (.xlsx)** aur naye mahine ki files upload karke data update kar sakte hain."
    )
    st.stop()

last_fy = get_last_financial_year(as_on_date)

with st.spinner("Data merge ho raha hai aur 6-Sheet Excel Dashboard + Master Backup generate ho rahe hain..."):
    old_sales, old_purchase, old_paid_df, old_pay_ref, is_legacy_bk = (
        pd.DataFrame(),
        pd.DataFrame(),
        pd.DataFrame(columns=["Party_Norm", "Paid_Key", "Payment_Date"]),
        pd.DataFrame(),
        False,
    )
    if backup_file:
        old_sales, old_purchase, old_paid_df, old_pay_ref, is_legacy_bk = read_master_backup(backup_file.getvalue())

    if is_legacy_bk and not ml_file:
        st.warning(
            "⚠️ Yeh purane format ka Master Backup hai (bina Party & Payment Date ke). "
            "100% accurate FY-wise matching ke liye ek baar apni full Multi Ledger file upload karke naya Master Backup download kar lein."
        )

    ml_df = read_register(ml_file.getvalue()) if ml_file else pd.DataFrame()
    new_paid_df = extract_paid_bills_from_ledger(ml_df)
    new_pay_ref = extract_payment_references(ml_df)
    new_pur = read_register(pur_file.getvalue()) if pur_file else pd.DataFrame()
    new_sal = read_register(sal_file.getvalue()) if sal_file else pd.DataFrame()

    # If upgrading from legacy backup with fresh Multi Ledger, prefer clean Party+Date records
    combined_paid_df = new_paid_df if (is_legacy_bk and ml_file) else merge_paid_bills(old_paid_df, new_paid_df)
    combined_sales = merge_registers(old_sales, new_sal)
    combined_purchase = merge_registers(old_purchase, new_pur)
    combined_pay_ref = merge_payment_references(old_pay_ref, new_pay_ref)

    sales_main, sales_out = process_register_outstanding(combined_sales, combined_paid_df, as_on_date, is_purchase=False)
    purchase_main, purchase_out = process_register_outstanding(combined_purchase, combined_paid_df, as_on_date, is_purchase=True)

    excel_bytes = build_excel_workbook(sales_main, purchase_main, sales_out, purchase_out, combined_pay_ref, last_fy)
    backup_bytes = build_master_backup_bytes(sales_main, purchase_main, combined_paid_df, combined_pay_ref)

d1, d2 = st.columns(2)
with d1:
    st.download_button(
        label="⬇️ Download 6-Sheet Outstanding & Payment Ref Dashboard (.xlsx)",
        data=excel_bytes,
        file_name=f"Outstanding_Dashboard_{as_on_date.strftime('%d-%b-%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
with d2:
    st.download_button(
        label="💾 Download Master Data Backup (.xlsx) — Agli Baar Update Ke Liye",
        data=backup_bytes,
        file_name=f"Master_Data_Backup_{as_on_date.strftime('%d-%b-%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

receipt_df = combined_pay_ref[combined_pay_ref["Flow"] == "Receipt (In)"].copy() if not combined_pay_ref.empty else pd.DataFrame()
payment_df = combined_pay_ref[combined_pay_ref["Flow"] == "Payment (Out)"].copy() if not combined_pay_ref.empty else pd.DataFrame()

tab1, tab2, tab3, tab4 = st.tabs([
    f"📈 Sales Outstanding ({len(sales_out)} Bills)",
    f"📉 Purchase Outstanding ({len(purchase_out)} Bills)",
    f"📥 Receipt Reference ({receipt_df['Chq.No. / Payment Ref'].nunique() if not receipt_df.empty else 0} Refs)",
    f"📤 Payment Reference ({payment_df['Chq.No. / Payment Ref'].nunique() if not payment_df.empty else 0} Refs)",
])

with tab1:
    render_outstanding_tab(sales_out, "sales", "Sales Outstanding", last_fy)

with tab2:
    render_outstanding_tab(purchase_out, "purchase", "Purchase Outstanding", last_fy)

with tab3:
    render_ref_tab(receipt_df, "rcpt", "Receipt")

with tab4:
    render_ref_tab(payment_df, "pay", "Payment")
