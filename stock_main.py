import streamlit as st
import pandas as pd

st.set_page_config(page_title="Stock vs Inventory & Returns", layout="wide")
st.title("Stock vs Inventory & Returns Dashboard")

# =========================================================
# CENTERED FILE UPLOADS (MAIN PAGE)
# =========================================================
st.subheader("Upload Required Files")

left, center, right = st.columns([1, 3, 1])

with center:
    sales_file = st.file_uploader("Sales Data (Sales Data.xlsx)", type=["xlsx"], key="sales")
    pm_file = st.file_uploader("PM Mapping (PM (1).xlsx)", type=["xlsx"], key="pm")
    inventory_file = st.file_uploader("Inventory (397629020426.csv)", type=["csv"], key="inv")
    working_file = st.file_uploader("Working Sheet (WORKING SHEET 2.xlsx)", type=["xlsx"], key="work")
    qwtt_file = st.file_uploader("QWTT Returns (QWTT-RETURNS_RECONCILIATION-*.csv)", type=["csv"], key="qwtt")
    fba_file = st.file_uploader("FBA Returns (397633020426.csv)", type=["csv"], key="fba")

# As per notebook sheet name
working_sheet_name = "Bluk Return Upload Snaphire"


# =========================================================
# HELPER FUNCTIONS – LOADING & PREPROCESSING
# =========================================================
@st.cache_data
def load_sales_data(file):
    return pd.read_excel(file)


@st.cache_data
def preprocess_sales(sales_df: pd.DataFrame) -> pd.DataFrame:
    df = sales_df.copy()

    # Purchase date to date
    df["purchase-date"] = pd.to_datetime(df["purchase-date"], errors="coerce").dt.date

    # Drop product-name == "-"
    df = df[~df["product-name"].astype(str).str.strip().eq("-")]

    # quantity != 0
    df = df[df["quantity"] != 0]

    # item-price != 0
    df = df[df["item-price"] != 0]

    # Remove item-status containing "cancelled"
    df = df[~df["item-status"].str.contains("cancelled", case=False, na=False)]

    return df


@st.cache_data
def enrich_sales_with_pm(sales_df: pd.DataFrame, pm_df: pd.DataFrame) -> pd.DataFrame:
    df = sales_df.copy()
    pm = pm_df.copy()

    # Normalize keys
    df["asin"] = df["asin"].astype(str).str.strip().str.upper()
    pm["ASIN"] = pm["ASIN"].astype(str).str.strip().str.upper()

    bm_map = pm.groupby("ASIN")["Brand Manager"].first()
    brand_map = pm.groupby("ASIN")["Brand"].first()

    df["Brand Manager"] = df["asin"].map(bm_map)
    df["Brand"] = df["asin"].map(brand_map)

    return df


@st.cache_data
def summarize_sales(sales_df: pd.DataFrame) -> pd.DataFrame:
    """
    Notebook:
    pivot_table = pd.pivot_table(Sales_Data, index=["Brand","asin"],
                                 values=["quantity","item-price"], aggfunc="sum")
    """
    pivot_table = pd.pivot_table(
        sales_df,
        index=["Brand", "asin"],
        values=["quantity", "item-price"],
        aggfunc="sum",
        fill_value=0,
    )
    return pivot_table


@st.cache_data
def merge_inventory(pivot_table: pd.DataFrame, inventory_df: pd.DataFrame):
    """
    Merge sales pivot with inventory to get afn quantities.
    Returns:
      - updated pivot_table
      - salesvsinventory (same as notebook)
    """
    inv = inventory_df.copy()

    # Reset index so Brand & asin become columns again
    pivot_table = pivot_table.reset_index()

    # Merge with Inventory to get afn-fulfillable-quantity & afn-reserved-quantity
    pivot_table = pivot_table.merge(
        inv[["asin", "afn-fulfillable-quantity", "afn-reserved-quantity"]],
        how="left",
        on="asin",
    )

    # This matches notebook's `salesvsinventory`
    salesvsinventory = pivot_table.copy()

    return pivot_table, salesvsinventory


@st.cache_data
def add_working_sheet_asin(working_df: pd.DataFrame, inventory_df: pd.DataFrame) -> pd.DataFrame:
    """
    Add asin to working_sheet using sku->asin mapping from Inventory.
    """
    inv = inventory_df.copy()
    ws = working_df.copy()

    if "sku" not in inv.columns or "asin" not in inv.columns:
        raise KeyError("Inventory must contain 'sku' and 'asin' columns.")
    if "Seller SKU" not in ws.columns:
        raise KeyError("Working sheet must contain 'Seller SKU' column.")

    asin_map = inv.set_index("sku")["asin"]
    ws["asin"] = ws["Seller SKU"].map(asin_map)

    return ws


# =========================================================
# HELPER FUNCTIONS – QWTT / FBA / FINAL PIVOT
# =========================================================
@st.cache_data
def process_qwtt_returns(pivot_table: pd.DataFrame,
                         working_df: pd.DataFrame,
                         qwtt_df: pd.DataFrame):
    """
    - Map Return Status from working_sheet to QWTT (VLOOKUP-style)
    - Create Received Status (SELLABLE / UNSELLABLE / In-transit)
    - Make pivot_qwtt (ASIN x Received Status, Units)
    - Merge SELLABLE / UNSELLABLE / In-transit into main pivot_table
    """
    ws = working_df.copy()
    QWTT = qwtt_df.copy()

    # Drop duplicates on Shipment ID
    QWTT = QWTT.drop_duplicates(subset=["Shipment ID"], keep="first")

    # VLOOKUP style mapping from working_sheet to QWTT
    lookup_col = ws.columns[0]   # column A in working_sheet
    return_col = ws.columns[5]   # column F in working_sheet

    ws["key_norm"] = ws[lookup_col].astype(str).str.strip().str.upper()
    QWTT["key_norm"] = QWTT.iloc[:, 1].astype(str).str.strip().str.upper()   # column B in QWTT

    return_map = ws.groupby("key_norm", as_index=True)[return_col].first()

    QWTT["Return Status"] = QWTT["key_norm"].map(return_map)
    QWTT = QWTT.drop(columns=["key_norm"])
    ws = ws.drop(columns=["key_norm"])

    # Received Status from Return Status
    rs = QWTT["Return Status"]
    mask_good = rs.astype(str).str.strip().str.lower() == "good"
    mask_nan = rs.isna()

    QWTT["Received Status"] = "UNSELLABLE"              # default
    QWTT.loc[mask_nan, "Received Status"] = "In-transit"
    QWTT.loc[mask_good, "Received Status"] = "SELLABLE"

    # Pivot: ASIN x Received Status (Units)  -> pivot_qwtt
    pivot_qwtt = pd.pivot_table(
        QWTT,
        index="ASIN",
        columns="Received Status",
        values="Units",
        aggfunc="sum",
        fill_value=0,
    )

    # Add column total & row total (Grand Total)
    pivot_qwtt["Grand Total"] = pivot_qwtt.sum(axis=1)
    pivot_qwtt.loc["Grand Total"] = pivot_qwtt.sum(axis=0)

    # Reset index for merge
    pivot_qwtt = pivot_qwtt.reset_index()

    # Ensure all three columns exist (SELLABLE, UNSELLABLE, In-transit)
    for col in ["In-transit", "SELLABLE", "UNSELLABLE"]:
        if col not in pivot_qwtt.columns:
            pivot_qwtt[col] = 0

    # Merge selected columns into pivot_table
    pivot_table = pivot_table.merge(
        pivot_qwtt[["ASIN", "In-transit", "SELLABLE", "UNSELLABLE"]],
        how="left",
        left_on="asin",
        right_on="ASIN",
    ).drop(columns=["ASIN"])

    return pivot_table, pivot_qwtt


@st.cache_data
def process_fba_returns(pivot_table: pd.DataFrame, fba_df: pd.DataFrame):
    """
    - Normalize detailed-disposition for unsellable types.
    - Create fba_pivot (asin x detailed-disposition, quantity) with Grand Total.
    - Merge SELLABLE / UNSELLABLE from FBA into main pivot_table as SELLABLE_fba / UNSELLABLE_fba.
    """
    fba = fba_df.copy()

    # Map UNSellable dispositions into "UNSELLABLE"
    unsellable_values = [
        "CUSTOMER_DAMAGED",
        "CARRIER_DAMAGED",
        "DEFECTIVE",
        "DAMAGED",
    ]
    fba["detailed-disposition"] = (
        fba["detailed-disposition"].str.upper().replace(unsellable_values, "UNSELLABLE")
    )

    # Pivot: asin x detailed-disposition (quantity)
    fba_pivot = pd.pivot_table(
        fba,
        index="asin",
        columns="detailed-disposition",
        values="quantity",
        aggfunc="sum",
        fill_value=0,
    )

    # Grand Total (column & row)
    fba_pivot["Grand Total"] = fba_pivot.sum(axis=1)
    fba_pivot.loc["Grand Total"] = fba_pivot.sum(axis=0)

    fba_pivot = fba_pivot.reset_index()

    # Ensure SELLABLE & UNSELLABLE columns exist
    for col in ["SELLABLE", "UNSELLABLE"]:
        if col not in fba_pivot.columns:
            fba_pivot[col] = 0

    # For merging into main pivot, rename so they’re clearly FBA
    fba_lookup = fba_pivot[["asin", "SELLABLE", "UNSELLABLE"]].rename(
        columns={
            "SELLABLE": "SELLABLE_fba",
            "UNSELLABLE": "UNSELLABLE_fba"
        }
    )

    # Merge FBA SELLABLE/UNSELLABLE into pivot_table
    pivot_table = pivot_table.merge(
        fba_lookup,
        how="left",
        on="asin",
    )

    # Return pivot_table + original fba_pivot (structure same as notebook)
    return pivot_table, fba_pivot


def finalize_multiindex_columns(pivot_table: pd.DataFrame) -> pd.DataFrame:
    """
    Build final MultiIndex column structure exactly like the notebook:
    ['', ''] for first 6 columns,
    then 'Return Seller Flex Return' (SELLABLE, UNSELLABLE, In-transit),
    then 'FBA Return' (SELLABLE, UNSELLABLE).
    """
    # 1) Rename to canonical internal names
    pivot_table = pivot_table.rename(columns={
        "Sum of quantity": "quantity_sum",
        "Sum of item-price": "item-price_sum",
        "quantity": "quantity_sum",
        "item-price": "item-price_sum",
        "afn-fulfillable-quantity": "afn-fulfillable-quantity",
        "afn-reserved-quantity": "afn-reserved-quantity",
        # QWTT returns
        "SELLABLE": "SELLABLE_return",
        "UNSELLABLE": "UNSELLABLE_return",
        "In-transit": "In-transit_return",
        # FBA already merged as SELLABLE_fba / UNSELLABLE_fba
    })

    # Ensure Brand is a column
    if "Brand" not in pivot_table.columns:
        pivot_table = pivot_table.reset_index()

    # 2) Select / order internal canonical columns
    internal_cols = [
        "Brand", "asin", "quantity_sum", "item-price_sum",
        "afn-fulfillable-quantity", "afn-reserved-quantity",
        "SELLABLE_return", "UNSELLABLE_return", "In-transit_return",
        "SELLABLE_fba", "UNSELLABLE_fba"
    ]

    existing = [c for c in internal_cols if c in pivot_table.columns]
    final_df = pivot_table[existing].copy()

    # 3) Build MultiIndex columns EXACTLY like the notebook
    top = [
        "", "", "", "",
        "", "",
        "Return Seller Flex Return", "Return Seller Flex Return", "Return Seller Flex Return",
        "FBA Return", "FBA Return"
    ][:len(existing)]

    bottom_map = {
        "Brand": "Brand",
        "asin": "asin",
        "quantity_sum": "Sum of quantity",
        "item-price_sum": "Sum of item-price",
        "afn-fulfillable-quantity": "afn-fulfillable-quantity",
        "afn-reserved-quantity": "afn-reserved-quantity",
        "SELLABLE_return": "SELLABLE",
        "UNSELLABLE_return": "UNSELLABLE",
        "In-transit_return": "In-transit",
        "SELLABLE_fba": "SELLABLE",
        "UNSELLABLE_fba": "UNSELLABLE",
    }
    bottom = [bottom_map[c] for c in existing]

    cols_tuples = list(zip(top, bottom))
    final_df.columns = pd.MultiIndex.from_tuples(cols_tuples)

    return final_df


# =========================================================
# MAIN PIPELINE
# =========================================================
missing = []
if sales_file is None:
    missing.append("Sales Data")
if pm_file is None:
    missing.append("PM Mapping")
if inventory_file is None:
    missing.append("Inventory")
if working_file is None:
    missing.append("Working Sheet")
if qwtt_file is None:
    missing.append("QWTT Returns")
if fba_file is None:
    missing.append("FBA Returns")

if missing:
    st.info("Please upload all required files above to run the pipeline.")
    st.write("Missing:", ", ".join(missing))
else:
    # 1) Load & clean sales
    Sales_Data_raw = load_sales_data(sales_file)
    Sales_Data = preprocess_sales(Sales_Data_raw)

    # 2) PM mapping
    PM = pd.read_excel(pm_file)
    Sales_Data = enrich_sales_with_pm(Sales_Data, PM)

    # 3) Sales pivot
    pivot_sales = summarize_sales(Sales_Data)   # index Brand, asin

    # 4) Inventory merge -> pivot_table + salesvsinventory
    Inventory = pd.read_csv(inventory_file)
    pivot_table, salesvsinventory = merge_inventory(pivot_sales, Inventory)

    # 5) Working sheet + asin
    working_sheet = pd.read_excel(working_file, sheet_name=working_sheet_name)
    working_sheet = add_working_sheet_asin(working_sheet, Inventory)

    # 6) QWTT processing -> update pivot_table + pivot_qwtt
    QWTT = pd.read_csv(qwtt_file)
    pivot_table, pivot_qwtt = process_qwtt_returns(pivot_table, working_sheet, QWTT)

    # 7) FBA processing -> update pivot_table + fba_pivot
    fba = pd.read_csv(fba_file)
    pivot_table, fba_pivot = process_fba_returns(pivot_table, fba)

    # 8) Final multi-index pivot_table
    final_pivot_table = finalize_multiindex_columns(pivot_table)

    # =====================================================
    # SHOW + DOWNLOAD ALL FOUR TABLES
    # =====================================================

    # -----------------------------------------------------
    # 1. Sales vs Inventory (WITH Grand Total row)
    # -----------------------------------------------------
    st.markdown("---")
    st.subheader("1. Sales vs Inventory (`salesvsinventory`)")

    salesvsinventory_display = salesvsinventory.copy()
    num_cols = salesvsinventory_display.select_dtypes(include="number").columns

    # Build Grand Total row
    total_row = salesvsinventory_display[num_cols].sum()
    for col in salesvsinventory_display.columns:
        if col not in num_cols:
            if col == "Brand":
                total_row[col] = "Grand Total"
            else:
                total_row[col] = ""

    salesvsinventory_display = pd.concat(
        [salesvsinventory_display, pd.DataFrame([total_row])],
        ignore_index=True
    )

    st.dataframe(salesvsinventory_display, use_container_width=True)

    csv_sales_inv = salesvsinventory_display.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download Sales vs Inventory as CSV",
        data=csv_sales_inv,
        file_name="salesvsinventory.csv",
        mime="text/csv",
    )

    # -----------------------------------------------------
    # 2. QWTT Pivot
    # -----------------------------------------------------
    st.markdown("---")
    st.subheader("2. QWTT Pivot (`pivot_qwtt`)")

    st.dataframe(pivot_qwtt, use_container_width=True)

    csv_qwtt = pivot_qwtt.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download QWTT Pivot as CSV",
        data=csv_qwtt,
        file_name="pivot_qwtt.csv",
        mime="text/csv",
    )

    # -----------------------------------------------------
    # 3. FBA Pivot
    # -----------------------------------------------------
    st.markdown("---")
    st.subheader("3. FBA Pivot (`fba_pivot`)")

    st.dataframe(fba_pivot, use_container_width=True)

    csv_fba = fba_pivot.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download FBA Pivot as CSV",
        data=csv_fba,
        file_name="fba_pivot.csv",
        mime="text/csv",
    )

    # -----------------------------------------------------
    # 4. Final Pivot Table (MultiIndex, as in notebook)
    # -----------------------------------------------------
    st.markdown("---")
    st.subheader("4. Final Pivot Table (`pivot_table_final`)")

    st.dataframe(final_pivot_table, use_container_width=True)

    # MultiIndex columns -> to_csv will output both header rows
    csv_final = final_pivot_table.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download Final Pivot Table as CSV",
        data=csv_final,
        file_name="pivot_table_final.csv",
        mime="text/csv",
    )
