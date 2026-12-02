import io
from datetime import date
import pandas as pd
import streamlit as st

# 1. Page Configuration & Custom Light Orange Theme (Shopee Brand Tone)
st.set_page_config(
    page_title="UGM - Shopee Settlement & Escrow Processor",
    page_icon="🧡",
    layout="wide",
)

# Custom CSS for Light Orange Styling
st.markdown(
    """
    <style>
    .stApp {
        background-color: #FFF7ED;
    }
    .main-header {
        background-color: #FFEDD5;
        padding: 20px;
        border-radius: 10px;
        border-left: 6px solid #EA580C;
        margin-bottom: 25px;
    }
    .main-header h1 {
        color: #9A3412;
        margin: 0;
        font-size: 26px;
    }
    .main-header p {
        color: #C2410C;
        margin: 5px 0 0 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# App Header Banner
st.markdown(
    """
    <div class="main-header">
        <h1>🧡 Shopee Financial Settlement & Escrow Processor</h1>
        <p>Urban Gardening Mom (UGM) Multi-Channel Accounting Engine</p>
    </div>
    """,
    unsafe_allow_html=True,
)


def clean_text(val, fallback=""):
    if pd.isna(val):
        return fallback
    s = str(val).strip()
    return fallback if s.lower() in ("", "nan", "none", "null") else s


def pick_first_col(df, candidates, fallback=""):
    for col in candidates:
        if col in df.columns:
            return df[col]
    return pd.Series([fallback] * len(df), index=df.index)


def load_shopee_income_df(uploaded_file):
    """Reads the 'Income' tab from a Shopee Income report by locating the 'Order ID' header row."""
    xls = pd.ExcelFile(uploaded_file)
    sheet_name = "Income" if "Income" in xls.sheet_names else xls.sheet_names[0]
    raw_df = pd.read_excel(xls, sheet_name=sheet_name, header=None)

    header_row_idx = 0
    for idx in range(min(25, len(raw_df))):
        row_vals = [str(v).strip() for v in raw_df.iloc[idx].tolist() if pd.notna(v)]
        if "Order ID" in row_vals:
            header_row_idx = idx
            break

    df = pd.read_excel(xls, sheet_name=sheet_name, header=header_row_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df


# 2. Sidebar Controls & Uploaders
st.sidebar.header("📁 Upload Raw Shopee Files")

orders_file = st.sidebar.file_uploader(
    "1. Upload Shopee Orders Export (.xlsx / .csv)",
    type=["xlsx", "csv"],
    key="shopee_orders_up",
)

income_file = st.sidebar.file_uploader(
    "2. Upload Shopee Income / Released Report (.xlsx / .csv)",
    type=["xlsx", "csv"],
    key="shopee_income_up",
)

st.sidebar.markdown("---")
st.sidebar.header("📅 Select Filter Date Range")

default_start = date(2026, 11, 9)
default_end = date(2026, 11, 13)

date_range = st.sidebar.date_input(
    "Target Order Creation Window",
    value=(default_start, default_end),
)

if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = date_range
elif isinstance(date_range, tuple) and len(date_range) == 1:
    start_date = end_date = date_range[0]
else:
    start_date = end_date = date_range

# 3. Processing Core Logic
if orders_file and income_file:
    with st.spinner("Processing Shopee files, grouping orders, and reconciling released funds..."):
        # Load Shopee Orders file
        if orders_file.name.lower().endswith(".csv"):
            df_ord = pd.read_csv(orders_file)
        else:
            ord_xls = pd.ExcelFile(orders_file)
            ord_sheet = "orders" if "orders" in ord_xls.sheet_names else ord_xls.sheet_names[0]
            df_ord = pd.read_excel(ord_xls, sheet_name=ord_sheet)

        df_ord.columns = [str(c).strip() for c in df_ord.columns]

        # Load Shopee Income file
        if income_file.name.lower().endswith(".csv"):
            df_inc = pd.read_csv(income_file)
            df_inc.columns = [str(c).strip() for c in df_inc.columns]
        else:
            df_inc = load_shopee_income_df(income_file)

        # Parse Order Creation Date
        df_ord["create_dt"] = pd.to_datetime(df_ord["Order Creation Date"], errors="coerce")

        start_ts = pd.Timestamp(start_date)
        end_ts = pd.Timestamp(end_date).replace(hour=23, minute=59, second=59)

        sub_ord = df_ord[
            (df_ord["create_dt"] >= start_ts) & (df_ord["create_dt"] <= end_ts)
        ].copy()

        if sub_ord.empty:
            st.warning(
                f"No Shopee orders found between {start_date.strftime('%b %d, %Y')} and {end_date.strftime('%b %d, %Y')}."
            )
        else:
            # Ensure numeric gross sales column
            gross_col = "Product Subtotal" if "Product Subtotal" in sub_ord.columns else "Grand Total"
            sub_ord["_gross_num"] = pd.to_numeric(sub_ord[gross_col], errors="coerce").fillna(0.0)

            sub_ord["_username_raw"] = pick_first_col(
                sub_ord, ["Username (Buyer)", "Username", "Buyer Username"], ""
            ).apply(lambda v: clean_text(v, ""))

            sub_ord["_receiver_raw"] = pick_first_col(
                sub_ord, ["Receiver Name", "Name", "Customer Name"], ""
            ).apply(lambda v: clean_text(v, ""))

            sub_ord["_city_raw"] = pick_first_col(
                sub_ord, ["City", "Town", "District"], ""
            ).apply(lambda v: clean_text(v, ""))

            sub_ord["_prov_raw"] = pick_first_col(
                sub_ord, ["Province", "Region", "State"], ""
            ).apply(lambda v: clean_text(v, ""))

            sub_ord["_addr_raw"] = pick_first_col(
                sub_ord, ["Delivery Address", "Address"], ""
            ).apply(lambda v: clean_text(v, "N/A"))

            phone_col = "Phone Number" if "Phone Number" in sub_ord.columns else None
            email_col = next((c for c in sub_ord.columns if "email" in c.lower()), None)

            sub_ord["_phone_raw"] = (
                sub_ord[phone_col].apply(lambda v: clean_text(v, "N/A")) if phone_col else "N/A"
            )
            sub_ord["_email_raw"] = (
                sub_ord[email_col].apply(lambda v: clean_text(v, "N/A")) if email_col else "N/A"
            )

            # Group multi-item orders by unique Order ID
            ord_grouped = sub_ord.groupby("Order ID", as_index=False).agg(
                {
                    "create_dt": "min",
                    "_username_raw": "first",
                    "_receiver_raw": "first",
                    "_addr_raw": "first",
                    "_city_raw": "first",
                    "_prov_raw": "first",
                    "_phone_raw": "first",
                    "_email_raw": "first",
                    "_gross_num": "sum",
                }
            )

            def resolve_names(row):
                u = clean_text(row["_username_raw"], "")
                r = clean_text(row["_receiver_raw"], "")
                final_u = u if u else (r if r else "Customer")
                final_c = final_u
                return pd.Series([final_c, final_u])

            def resolve_city_prov(row):
                city = clean_text(row["_city_raw"], "")
                prov = clean_text(row["_prov_raw"], "")
                if city and prov and city.lower() != prov.lower():
                    return f"{city}, {prov}"
                return city or prov or "N/A"

            ord_grouped[["Customer Name", "Username"]] = ord_grouped.apply(resolve_names, axis=1)
            ord_grouped["City / Province"] = ord_grouped.apply(resolve_city_prov, axis=1)

            ord_grouped["Order ID"] = ord_grouped["Order ID"].astype(str).str.strip()
            ord_grouped["Customer Address"] = ord_grouped["_addr_raw"].apply(
                lambda v: clean_text(v, "N/A")
            )
            ord_grouped["Customer Contact Number"] = ord_grouped["_phone_raw"].apply(
                lambda v: clean_text(v, "N/A")
            )
            ord_grouped["Customer Email Address"] = ord_grouped["_email_raw"].apply(
                lambda v: clean_text(v, "N/A")
            )
            ord_grouped["Gross Sales"] = ord_grouped["_gross_num"].round(2)
            ord_grouped["Platform"] = "Shopee"
            ord_grouped["Transaction Date"] = ord_grouped["create_dt"].dt.strftime("%Y-%m-%d %H:%M")

            # Aggregate released funds from Income sheet by Order ID
            payout_col = "Total Released Amount (₱)"
            if payout_col not in df_inc.columns:
                matches = [c for c in df_inc.columns if "released amount" in c.lower()]
                payout_col = matches[0] if matches else df_inc.columns[-1]

            df_inc["Order ID"] = df_inc["Order ID"].astype(str).str.strip()
            df_inc[payout_col] = pd.to_numeric(df_inc[payout_col], errors="coerce").fillna(0.0)

            inc_grouped = df_inc.groupby("Order ID", as_index=False)[payout_col].sum()
            inc_grouped.rename(columns={payout_col: "Released_Raw"}, inplace=True)

            # Match orders against released income
            reconciled = pd.merge(ord_grouped, inc_grouped, on="Order ID", how="left")
            reconciled["Is_Released"] = reconciled["Released_Raw"].notna()

            final_cols = [
                "Order ID",
                "Customer Name",
                "Username",
                "Customer Address",
                "City / Province",
                "Customer Contact Number",
                "Customer Email Address",
                "Gross Sales",
                "Discounts & Platform Charges",
                "Funds Release",
                "Platform",
                "Transaction Date",
            ]

            cleared_df = reconciled[reconciled["Is_Released"]].copy()
            cleared_df["Funds Release"] = cleared_df["Released_Raw"].round(2)
            cleared_df["Discounts & Platform Charges"] = (
                cleared_df["Gross Sales"] - cleared_df["Funds Release"]
            ).round(2)
            cleared_clean = cleared_df[final_cols].sort_values(by="Transaction Date")

            escrow_df = reconciled[~reconciled["Is_Released"]].copy()
            escrow_df["Funds Release"] = 0.00
            escrow_df["Discounts & Platform Charges"] = 0.00
            escrow_clean = escrow_df[final_cols].sort_values(by="Transaction Date")

            # 4. Summary Metrics Display
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Total Window Orders", len(reconciled))
            with col2:
                st.metric("Cleared Payout Orders", len(cleared_clean))
            with col3:
                st.metric("Pending Escrow Orders", len(escrow_clean))
            with col4:
                st.metric("Net Cash Released", f"₱{cleared_clean['Funds Release'].sum():,.2f}")

            st.markdown("---")

            # 5. Interactive Tabs
            tab1, tab2 = st.tabs(["✅ Cleared Settlements", "⏳ Pending Escrow"])

            with tab1:
                st.subheader(f"Cleared Shopee Cash Payouts ({len(cleared_clean)} Orders)")
                st.dataframe(cleared_clean, use_container_width=True)

                t_gross = cleared_clean["Gross Sales"].sum()
                t_charges = cleared_clean["Discounts & Platform Charges"].sum()
                t_funds = cleared_clean["Funds Release"].sum()
                st.info(
                    f"**Cleared Payout Totals:** Gross Sales: **₱{t_gross:,.2f}** | "
                    f"Discounts & Platform Charges: **₱{t_charges:,.2f}** | "
                    f"Funds Release: **₱{t_funds:,.2f}**"
                )

            with tab2:
                st.subheader(f"Shopee Orders Pending Escrow Release ({len(escrow_clean)} Orders)")
                st.dataframe(escrow_clean, use_container_width=True)

                e_gross = escrow_clean["Gross Sales"].sum()
                st.warning(
                    f"**Pending Escrow Totals:** Orders in Escrow / Awaiting Release: **{len(escrow_clean)}** | "
                    f"Escrow Gross Sales: **₱{e_gross:,.2f}**"
                )

            # 6. Generate Downloadable Excel File (UGM-SHOPEE-date range.xlsx)
            start_str = start_date.strftime("%b%d").lower()
            end_str = end_date.strftime("%b%d-%Y").lower()
            output_filename = f"UGM-SHOPEE-{start_str}-{end_str}.xlsx"

            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
                cleared_clean.to_excel(writer, sheet_name="Cleared Settlements", index=False)
                escrow_clean.to_excel(writer, sheet_name="Shopee Pending Escrow", index=False)

            st.markdown("---")
            st.sidebar.markdown("### 📥 Download Output")
            st.sidebar.download_button(
                label=f"Download {output_filename}",
                data=excel_buffer.getvalue(),
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

else:
    st.info("👈 Please upload both raw Shopee files in the left sidebar to begin processing.")
