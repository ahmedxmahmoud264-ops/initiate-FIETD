import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime, timedelta

st.set_page_config(page_title="Groupe SEB | FIETD from T.T", page_icon="📦", layout="wide")

# --- Header ---
st.markdown("""
<div style="padding:18px;border-radius:18px;border:1px solid #eee;background:linear-gradient(180deg, #ffffff, #f8fafc);">
  <h1 style="margin:0;font-size:28px;">📦 Groupe SEB Logistics — FIETD Calculator</h1>
  <p style="margin:6px 0 0 0;font-size:15px;color:#334155;">
    Compute <b>FIETD</b> as <i>Required Date (FIETA)</i> minus the <i>port‑to‑port Transit Time</i> (days), matched by <b>Sold To Party Code</b>.
  </p>
</div>
""", unsafe_allow_html=True)

with st.expander("ℹ️ Expected Columns (Orders file)", expanded=False):
    st.markdown("""
    **We will output exactly these columns (in order):**
    1. Sold To Party Code  
    2. Sold To Party  
    3. Customer PO#  
    4. BEA PO#  
    5. PO Issued Date  
    6. Required Date (FIETA)  
    7. Item No.  
    8. Item Description  
    9. PO_Qty  
    10. Delivered QTY  
    11. Remaining QTY  
    12. FIETD *(original if present in your export)*  
    13. FIETD from T.T *(calculated here)*  
    14. Raw Line Status


    **Column name synonyms accepted from your Orders file:**  
    - Sold To Party Code → `['Sold To Party Code','CardCode','Customer Code','Customer code']`  
    - Sold To Party → `['Sold To Party','CardName','Customer Name']`  
    - Customer PO# → `['Customer PO#','NumAtCard','Customer PO']`  
    - BEA PO# → `['BEA PO#','DocNum']`  
    - PO Issued Date → `['PO Issued Date','DocDate','PO Date','Order Date']`  
    - Required Date → `['Required Date','FIETA','ReqDate']`  
    - Item No. → `['Item No.','Item No','Item','ItemCode']`  
    - Item Description → `['Item Description','Dscription','Description']`  
    - PO_Qty → `['PO_Qty','Quantity','PO Qty','PO Quantity']`  
    - Delivered QTY → `['Delivered QTY','DelivrdQty','Delivered Quantity']`  
    - Remaining QTY → `['Remaining QTY','OpenQty','Remaining Quantity']`  
    - FIETD → `['FIETD','U_SEBfdrsq']`  
    - Raw Line Status → `['Raw Line Status','LineStatus','Line Status']`
    """)

# --- Uploaders ---
col_up1, col_up2 = st.columns([2,1])
with col_up1:
    orders_file = st.file_uploader("Upload Orders Excel (SAP B1 query export)", type=["xlsx", "xls"])
with col_up2:
    tt_file = st.file_uploader("Upload T.T Mapping (optional – defaults to 'tt_mapping.xlsx')", type=["xlsx", "xls"])

# --- Load TT mapping (either uploaded or default) ---
@st.cache_data
def load_tt_mapping(file_obj):
    if file_obj is None:
        try:
            tt_df = pd.read_excel("tt_mapping.xlsx")
        except Exception:
            st.error("No TT mapping uploaded and 'tt_mapping.xlsx' not found next to the app.")
            return None
    else:
        tt_df = pd.read_excel(file_obj)
    # Standardize columns
    rename_map = {}
    for c in tt_df.columns:
        cl = str(c).strip().lower()
        if cl in ["customer code","customer code.","customercode","sold to party code","cardcode"]:
            rename_map[c] = "CustomerCode"
        elif "t.t" in cl or "transit" in cl:
            rename_map[c] = "TransitTimeDays"
    tt_df = tt_df.rename(columns=rename_map)
    if "CustomerCode" not in tt_df.columns or "TransitTimeDays" not in tt_df.columns:
        st.error("TT mapping must contain columns for CustomerCode and TransitTimeDays.")
        return None
    tt_df["CustomerCode"] = tt_df["CustomerCode"].astype(str).str.strip()
    tt_df["TransitTimeDays"] = pd.to_numeric(tt_df["TransitTimeDays"], errors="coerce")
    tt_df = tt_df.drop_duplicates(subset=["CustomerCode"]).reset_index(drop=True)
    return tt_df

tt_map = load_tt_mapping(tt_file)

# --- Normalization helpers ---
def normalize_orders_columns(df: pd.DataFrame) -> pd.DataFrame:
    targets = {
        "Sold To Party Code": ["sold to party code","cardcode","customer code","customer code."],
        "Sold To Party": ["sold to party","cardname","customer name"],
        "Customer PO#": ["customer po#","numatcard","customer po"],
        "BEA PO#": ["bea po#","docnum"],
        "PO Issued Date": ["po issued date","docdate","po date","order date"],
        "Required Date": ["required date","fieta","reqdate"],
        "Item No.": ["item no.","item no","item","itemcode"],
        "Item Description": ["item description","dscription","description"],
        "PO_Qty": ["po_qty","quantity","po qty","po quantity"],
        "Delivered QTY": ["delivered qty","delivrdqty","delivered quantity"],
        "Remaining QTY": ["remaining qty","openqty","remaining quantity"],
        "FIETD": ["fietd","u_sebfdrsq"],
        "Raw Line Status": ["raw line status","linestatus","line status"],
    }
    col_map = {}
    lower_cols = {str(c).strip().lower(): c for c in df.columns}
    for target, aliases in targets.items():
        for alias in aliases:
            if alias in lower_cols:
                col_map[lower_cols[alias]] = target
                break
    return df.rename(columns=col_map)

# --- Required output column order ---
OUTPUT_ORDER = [
    "Sold To Party Code","Sold To Party","Customer PO#","BEA PO#",
    "PO Issued Date","Required Date","Item No.","Item Description",
    "PO_Qty","Delivered QTY","Remaining QTY","FIETD","FIETD from T.T",
    "Raw Line Status"
]

# --- Main processing ---
if orders_file is not None:
    try:
        orders_df = pd.read_excel(orders_file)
    except Exception as e:
        st.error(f"Could not read your Orders file: {e}")
        st.stop()

    orders_df = normalize_orders_columns(orders_df)

    # Validation
    required_min = ["Sold To Party Code","Required Date"]
    missing = [c for c in required_min if c not in orders_df.columns]
    if missing:
        st.error(f"Orders file missing required column(s): {', '.join(missing)}.")
        st.dataframe(orders_df.head(20))
        st.stop()

    # Types and cleaning
    orders_df["Sold To Party Code"] = orders_df["Sold To Party Code"].astype(str).str.strip()
    orders_df["Required Date"] = pd.to_datetime(orders_df["Required Date"], errors="coerce")

    if tt_map is None:
        st.stop()

    # Merge TT using Sold To Party Code
    merged = orders_df.merge(
        tt_map.rename(columns={"CustomerCode":"Sold To Party Code"}),
        on="Sold To Party Code", how="left"
    )

    # Compute FIETD from T.T
    merged["FIETD from T.T"] = merged.apply(
        lambda r: (r["Required Date"] - pd.Timedelta(days=float(r["TransitTimeDays"])))
                  if pd.notnull(r.get("Required Date")) and pd.notnull(r.get("TransitTimeDays")) else pd.NaT,
        axis=1
    )

    # Prepare output subset (preserve order, include if present)
    out_df = pd.DataFrame()
    for col in OUTPUT_ORDER:
        if col == "FIETD":  # original FIETD may or may not exist
            if "FIETD" in merged.columns:
                out_df[col] = merged["FIETD"]
            else:
                out_df[col] = pd.NaT
        else:
            if col in merged.columns:
                out_df[col] = merged[col]
            else:
                out_df[col] = None  # keep column present but empty if absent in source

    # Display pretty KPIs
    total_rows = len(out_df)
    matched_tt = int(merged["TransitTimeDays"].notna().sum())
    unmatched_tt = total_rows - matched_tt
    avg_tt = float(pd.to_numeric(merged["TransitTimeDays"], errors="coerce").dropna().mean()) if matched_tt > 0 else 0.0

    k1, k2, k3 = st.columns(3)
    k1.metric("Total Lines", f"{total_rows:,}")
    k2.metric("Lines with TT matched", f"{matched_tt:,}", delta=f"{(matched_tt/total_rows*100 if total_rows else 0):.1f}%")
    k3.metric("Avg Transit Time (days)", f"{avg_tt:.1f}")

    if unmatched_tt > 0:
        st.warning(f"{unmatched_tt:,} line(s) have no T.T match for the provided Sold To Party Code.")

    st.success("✅ FIETD from T.T computed and columns prepared for export.")
    st.dataframe(out_df.head(300))

    # Download
    def to_excel_bytes(df):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False, sheet_name="FIETD_Result")
        return output.getvalue()

    fname = f"GroupeSEB_FIETD_Result_{datetime.now().strftime('%Y%m%d')}.xlsx"
    st.download_button(
        label="⬇️ Download Results (Excel)",
        data=to_excel_bytes(out_df),
        file_name=fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
else:
    st.info("Upload your Orders Excel on the left to begin.")
