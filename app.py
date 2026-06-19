
import streamlit as st
import pandas as pd
from datetime import datetime
from collections import defaultdict
import io

# =====================================================
# CONFIG
# =====================================================

st.set_page_config(
    page_title="PO Tracking Processor",
    layout="wide"
)

st.title("PO Tracking Processor")
st.markdown("Upload Open CD file and generate PO Tracking report")

# =====================================================
# COLUMN MAPPING
# =====================================================

PART_COL = "Part_No"
VENDOR_COL = "Vendor_Code"
SITE_COL = "Site"

STORE_COL = "Store_Qty"
IQC_COL = "IQC_QTY"
PO_COL = "PO_QTY"
ASN_COL = "Asn Qty"

# =====================================================
# HELPERS
# =====================================================

def safe_rename_column(df, old_name, new_name):

    if old_name not in df.columns:
        return df

    target = new_name
    i = 1

    while target in df.columns:
        target = f"{new_name}_{i}"
        i += 1

    return df.rename(columns={old_name: target})


def detect_month_columns(df):

    month_cols = []

    for col in df.columns:

        try:

            dt = pd.to_datetime(
                str(col),
                errors="raise"
            )

            if dt.year >= 2024:
                month_cols.append(col)

        except:
            pass

    return month_cols


def get_supply(row):

    supply = 0

    for col in [
        STORE_COL,
        IQC_COL,
        PO_COL,
        ASN_COL
    ]:

        if col in row.index:

            val = pd.to_numeric(
                row[col],
                errors="coerce"
            )

            if pd.notna(val):
                supply += val

    return supply


def calculate_runout(row, month_cols):

    supply = get_supply(row)

    cumulative_demand = 0

    for month_no, col in enumerate(
        month_cols,
        start=1
    ):

        demand = pd.to_numeric(
            row[col],
            errors="coerce"
        )

        demand = 0 if pd.isna(demand) else demand

        cumulative_demand += demand

        if cumulative_demand > supply:

            return month_no - 1

    return 999


def calculate_excess(row, month_cols):

    supply = get_supply(row)

    total_demand = (
        pd.to_numeric(
            row[month_cols],
            errors="coerce"
        )
        .fillna(0)
        .sum()
    )

    return max(
        0,
        supply - total_demand
    )


def calculate_classification(row, month_cols):

    active_months = (
        pd.to_numeric(
            row[month_cols],
            errors="coerce"
        )
        .fillna(0)
        .gt(0)
        .sum()
    )

    ratio = active_months / len(month_cols)

    if ratio >= 0.8:
        return "Fast Moving"

    return "Slow Moving"


def calculate_status(row):

    runout = row["Run_out_stock_until"]

    if runout >= 18:
        return "Excess PO"

    if runout <= 5:
        return "Lack PO"

    if runout <= 9:
        return "Lack PO"

    return "Follow"


# =====================================================
# MAIN PROCESS
# =====================================================

def process_file(df):

    today_col_name = datetime.today().strftime(
        "%d-%b-%Y"
    )

    df = safe_rename_column(
        df,
        "Past due",
        today_col_name
    )

    if "Type" in df.columns:

        df = df[
            df["Type"].isin(
                ["Firm", "Forecast"]
            )
        ].copy()

    # ==========================================
    # GROUP DATE TO MONTH
    # ==========================================

    col_month_map = {}

    for col in df.columns:

        try:

            dt = pd.to_datetime(
                str(col),
                errors="raise"
            )

            col_month_map[col] = (
                dt.strftime("%Y-%m")
            )

        except:
            pass

    month_groups = defaultdict(list)

    for col, month in col_month_map.items():
        month_groups[month].append(col)

    info_cols = [
        c
        for c in df.columns
        if c not in col_month_map
    ]

    df_info = df[info_cols].copy()

    df_months = pd.DataFrame(index=df.index)

    for month, cols in sorted(
        month_groups.items()
    ):

        df_months[month] = (
            df[cols]
            .apply(
                pd.to_numeric,
                errors="coerce"
            )
            .sum(
                axis=1,
                skipna=True
            )
        )

    df_result = pd.concat(
        [
            df_info.reset_index(drop=True),
            df_months.reset_index(drop=True)
        ],
        axis=1
    )

    # ==========================================
    # GROUP BY
    # ==========================================

    groupby_cols = [
        VENDOR_COL,
        SITE_COL,
        PART_COL
    ]

    groupby_cols = [
        c for c in groupby_cols
        if c in df_result.columns
    ]

    agg_dict = {}

    for col in df_result.columns:

        if col in groupby_cols:
            continue

        if pd.api.types.is_numeric_dtype(
            df_result[col]
        ):
            agg_dict[col] = "sum"
        else:
            agg_dict[col] = "first"

    df_result = (
        df_result
        .groupby(
            groupby_cols,
            dropna=False
        )
        .agg(agg_dict)
        .reset_index()
    )

    # ==========================================
    # KPI
    # ==========================================

    month_cols = detect_month_columns(
        df_result
    )

    df_result["Run_out_stock_until"] = (
        df_result.apply(
            lambda r:
            calculate_runout(
                r,
                month_cols
            ),
            axis=1
        )
    )

    df_result["Qty_Excess"] = (
        df_result.apply(
            lambda r:
            calculate_excess(
                r,
                month_cols
            ),
            axis=1
        )
    )

    df_result["Classification"] = (
        df_result.apply(
            lambda r:
            calculate_classification(
                r,
                month_cols
            ),
            axis=1
        )
    )

    df_result["Status"] = (
        df_result.apply(
            calculate_status,
            axis=1
        )
    )

    return df_result


# =====================================================
# UPLOAD
# =====================================================

uploaded_file = st.file_uploader(
    "Upload Excel File",
    type=["xlsx", "xls", "xlsb"]
)

if uploaded_file:

    try:

        with st.spinner(
            "Reading file..."
        ):

            if uploaded_file.name.endswith(
                ".xlsb"
            ):

                df = pd.read_excel(
                    uploaded_file,
                    engine="pyxlsb"
                )

            else:

                df = pd.read_excel(
                    uploaded_file
                )

        st.success(
            f"Loaded {len(df):,} rows"
        )

        if st.checkbox(
            "Show Columns"
        ):

            st.write(
                df.columns.tolist()
            )

        st.dataframe(
            df.head(),
            use_container_width=True
        )

        if st.button(
            "Run Data Processing",
            type="primary"
        ):

            result = process_file(df)

            st.success(
                f"Completed - {len(result):,} rows"
            )

            st.dataframe(
                result.head(50),
                use_container_width=True
            )

            output = io.BytesIO()

            with pd.ExcelWriter(
                output,
                engine="openpyxl"
            ) as writer:

                result.to_excel(
                    writer,
                    index=False,
                    sheet_name="Result"
                )

            st.download_button(
                label="Download Result",
                data=output.getvalue(),
                file_name=f"PO_Tracking_{datetime.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:

        st.error(str(e))
