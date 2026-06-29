import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import os
import io
import importlib
import process_data as pd_proc
importlib.reload(pd_proc)

# Set page configuration
st.set_page_config(
    page_title="WealthView | MF Portfolio Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Premium CSS Styling
st.markdown("""
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    
    .main-title {
        font-family: 'Inter', sans-serif;
        font-size: 2.5rem;
        font-weight: 700;
        color: #1D3557;
        margin-bottom: 0.2rem;
    }
    
    .subtitle {
        font-size: 1.05rem;
        color: #457B9D;
        margin-bottom: 1.5rem;
        font-weight: 400;
    }
    
    .metric-card {
        background: linear-gradient(135deg, #ffffff 0%, #f8f9fa 100%);
        border: 1px solid #e9ecef;
        border-radius: 12px;
        padding: 1.5rem;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.03);
        transition: transform 0.2s ease-in-out, box-shadow 0.2s ease-in-out;
    }
    
    .metric-card:hover {
        transform: translateY(-4px);
        box-shadow: 0 10px 15px rgba(0, 0, 0, 0.05);
    }
    
    .metric-title {
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        color: #6C757D;
        letter-spacing: 0.5px;
        margin-bottom: 0.4rem;
    }
    
    .metric-value {
        font-size: 1.85rem;
        font-weight: 700;
        color: #1D3557;
    }
    
    .metric-delta {
        font-size: 0.9rem;
        font-weight: 600;
        margin-top: 0.5rem;
        display: flex;
        align-items: center;
    }
    
    .delta-up {
        color: #2A9D8F;
    }
    
    .delta-down {
        color: #E76F51;
    }

    .section-header {
        font-size: 1.4rem;
        font-weight: 600;
        color: #1D3557;
        margin-top: 1.5rem;
        margin-bottom: 1rem;
        border-left: 4px solid #457B9D;
        padding-left: 0.5rem;
    }
    
    .action-banner {
        background: #F1FAEE;
        border-radius: 12px;
        padding: 1rem 1.5rem;
        margin-bottom: 1.5rem;
        border-left: 4px solid #A8DADC;
        display: flex;
        align-items: center;
        justify-content: space-between;
    }
</style>
""", unsafe_allow_html=True)

# Title Block
st.markdown("<h1 class='main-title'>WealthView Portfolio Analytics</h1>", unsafe_allow_html=True)
st.markdown("<p class='subtitle'>Upload your consolidated mutual fund statement (PDF or Excel) to compile your summary report and view interactive dashboard metrics.</p>", unsafe_allow_html=True)

# Initialize Session State
if "use_sample" not in st.session_state:
    st.session_state.use_sample = False

# Sidebar Master Registry File Uploader
st.sidebar.markdown("### 📁 Master Registry")
uploaded_master = st.sidebar.file_uploader(
    "Upload Custom Master Registry", 
    type=["xlsx", "xls"],
    help="Upload your master registry mapping file (Excel format). If not provided, defaults to the local 'Book3.xlsx'."
)

# File Uploader Section
uploaded_files = st.file_uploader(
    "Upload Portfolio Statement(s) (PDF or Excel format)", 
    type=["pdf", "xlsx", "xls"],
    accept_multiple_files=True,
    help="Upload one or more CAMS/KFintech account statements. You can upload multiple files at once."
)

# Render Upload Prompt if nothing is uploaded or selected
if not uploaded_files and not st.session_state.use_sample:
    st.markdown("""
    <div style="background: #F8F9FA; border-radius: 12px; padding: 2rem; border: 1px dashed #CED4DA; margin-top: 1.5rem; text-align: center;">
        <h4 style="color: #1D3557; margin-bottom: 1rem;">👋 Welcome! Please upload one or more statements to begin</h4>
        <p style="color: #6C757D; font-size: 0.95rem; margin-bottom: 1.5rem;">
            Upload your account statements (PDF or Excel format) to dynamically parse all holdings, extract Cost & Market values, and map them to the <strong>Book3.xlsx</strong> master file. 
            You can upload multiple files at once (e.g. for different family members or brokers) to see them merged together!
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    col_sample, _ = st.columns([1, 4])
    with col_sample:
        if st.button("🚀 Load Sample Portfolio (Ami17_april.pdf)"):
            st.session_state.use_sample = True
            st.rerun()
    st.stop()

# -----------------
# DATA PROCESSING PIPELINE
# -----------------
df_details = pd.DataFrame()
excel_bytes = None

# Select master registry file
master_file = uploaded_master if uploaded_master is not None else "Book3.xlsx"

try:
    if uploaded_files:
        parsed_dfs = []
        for u_file in uploaded_files:
            file_name = u_file.name
            file_ext = file_name.split(".")[-1].lower()
            
            # Process each file in memory
            if file_ext == "pdf":
                df_single = pd_proc.parse_pdf(u_file)
            elif file_ext in ["xlsx", "xls"]:
                df_single = pd_proc.parse_excel(u_file)
            else:
                continue
                
            if not df_single.empty:
                parsed_dfs.append(df_single)
                
        if parsed_dfs:
            # Concatenate all parsed results
            combined_pdf_df = pd.concat(parsed_dfs, ignore_index=True)
            # De-duplicate by unique key
            combined_pdf_df = combined_pdf_df.drop_duplicates(subset=["Concat"], keep="first")
            
            # Process data and generate Excel report bytes in memory
            df_details, excel_bytes = pd_proc.process_and_generate_bytes_from_df(
                combined_pdf_df, master_file
            )
        else:
            st.error("Could not parse any valid mutual fund holdings from the uploaded file(s).")
            st.stop()
    else:
        # Load sample PDF
        if os.path.exists("Ami17_april.pdf"):
            with open("Ami17_april.pdf", "rb") as f:
                df_details, excel_bytes = pd_proc.process_and_generate_bytes(
                    f, "pdf", master_file
                )
        else:
            st.error("Sample statement 'Ami17_april.pdf' not found. Please upload a file to begin.")
            st.stop()
except Exception as e:
    st.error(f"❌ Error processing statement file: {e}")
    st.stop()

if df_details.empty:
    st.warning("⚠️ Statement processed, but no mutual fund holdings matching the master registry could be parsed. Check that the statement contains valid ISINs and folio numbers.")
    st.stop()

# -----------------
# SIDEBAR ACTIONS & RESET
# -----------------
st.sidebar.markdown("### 🔍 Portfolio Filters")

# If using sample, show option to clear and upload
if st.session_state.use_sample:
    st.sidebar.info("💡 Currently viewing sample portfolio (Ami17_april.pdf)")
    if st.sidebar.button("🔄 Upload My Statement"):
        st.session_state.use_sample = False
        st.rerun()

# Dynamic Filters in Sidebar
all_investors = sorted(df_details["Investor"].unique().tolist())
default_investor = ["Ami Randeria"] if "Ami Randeria" in all_investors else all_investors
selected_investors = st.sidebar.multiselect(
    "Select Investor(s)",
    options=all_investors,
    default=default_investor,
    help="Filter by investor name"
)

df_filtered_investor = df_details[df_details["Investor"].isin(selected_investors)] if selected_investors else df_details

all_sectors = sorted(df_filtered_investor["Sector"].unique().tolist())
selected_sectors = st.sidebar.multiselect(
    "Select Sector(s)",
    options=all_sectors,
    default=all_sectors
)

df_filtered_sector = df_filtered_investor[df_filtered_investor["Sector"].isin(selected_sectors)] if selected_sectors else df_filtered_investor

all_schemes = sorted(df_filtered_sector["Scheme Name"].unique().tolist())
selected_schemes = st.sidebar.multiselect(
    "Select Scheme Name(s)",
    options=all_schemes,
    default=all_schemes
)

# Final filtered dataframe
df_filtered = df_filtered_sector[df_filtered_sector["Scheme Name"].isin(selected_schemes)] if selected_schemes else df_filtered_sector

# Download Excel Button in Sidebar
st.sidebar.markdown("---")
st.sidebar.markdown("### 📥 Reports & Export")
if excel_bytes:
    st.sidebar.download_button(
        label="📥 Download Excel Report",
        data=excel_bytes,
        file_name="final_portfolio_summary.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Download the complete Excel sheet containing live SUMIFS formulas."
    )

# -----------------
# EXCEL ACTION BANNER (MAIN PANEL)
# -----------------
if excel_bytes:
    col_banner_txt, col_banner_btn = st.columns([3, 1])
    with col_banner_txt:
        st.markdown(f"""
        <div style="background: #E8F0FE; padding: 0.9rem; border-radius: 8px; border-left: 4px solid #1A73E8; font-size: 0.9rem; color: #1D3557; font-weight: 500;">
            📥 Report compilation complete. Your downloadable final summary sheet contains live Excel formulas matching your master format!
        </div>
        """, unsafe_allow_html=True)
    with col_banner_btn:
        st.download_button(
            label="📥 Download Excel Summary",
            data=excel_bytes,
            file_name="final_portfolio_summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            help="Download the final summary report with active SUMIFS formulas."
        )
    st.markdown("<div style='margin-bottom: 1.5rem;'></div>", unsafe_allow_html=True)

# -----------------
# CALCULATION ENGINE
# -----------------
total_cost = float(df_filtered["Cost Value"].sum())
total_mkt = float(df_filtered["Market Value"].sum())
gain_loss = total_mkt - total_cost
roi = (gain_loss / total_cost * 100) if total_cost > 0 else 0.0

# -----------------
# METRIC CARDS
# -----------------
col1, col2, col3, col4 = st.columns(4)

with col1:
    st.markdown(f"""
    <div class="metric-card">
        <div class="metric-title">Total Cost Value</div>
        <div class="metric-value">₹{total_cost:,.2f}</div>
        <div class="metric-delta" style="color: #6C757D;">Invested Capital</div>
    </div>
    """, unsafe_allow_html=True)

with col2:
    st.markdown(f"""
    <div class="metric-card">
        <div class="metric-title">Total Market Value</div>
        <div class="metric-value">₹{total_mkt:,.2f}</div>
        <div class="metric-delta" style="color: #6C757D;">Current Valuation</div>
    </div>
    """, unsafe_allow_html=True)

gain_class = "delta-up" if gain_loss >= 0 else "delta-down"
gain_prefix = "+" if gain_loss >= 0 else ""

with col3:
    st.markdown(f"""
    <div class="metric-card">
        <div class="metric-title">Total Gain / Loss</div>
        <div class="metric-value {gain_class}">{gain_prefix}₹{gain_loss:,.2f}</div>
        <div class="metric-delta {gain_class}">
            {gain_prefix if gain_loss >= 0 else ""}Absolute Growth
        </div>
    </div>
    """, unsafe_allow_html=True)

with col4:
    roi_class = "delta-up" if roi >= 0 else "delta-down"
    roi_prefix = "+" if roi >= 0 else ""
    st.markdown(f"""
    <div class="metric-card">
        <div class="metric-title">Portfolio ROI (%)</div>
        <div class="metric-value {roi_class}">{roi_prefix}{roi:.2f}%</div>
        <div class="metric-delta {roi_class}">
            Return on Capital
        </div>
    </div>
    """, unsafe_allow_html=True)

# -----------------
# VISUALIZATIONS SECTION
# -----------------
st.markdown("<div class='section-header'>Portfolio Distribution & Allocation</div>", unsafe_allow_html=True)

v_col1, v_col2 = st.columns(2)

with v_col1:
    sector_summary = df_filtered.groupby("Sector")["Market Value"].sum().reset_index()
    sector_summary = sector_summary[sector_summary["Market Value"] > 0]
    
    if not sector_summary.empty:
        fig_sector = px.pie(
            sector_summary,
            names="Sector",
            values="Market Value",
            hole=0.45,
            title="Sector Allocation (Market Value)",
            color_discrete_sequence=px.colors.qualitative.Prism
        )
        fig_sector.update_traces(textposition='inside', textinfo='percent+label')
        fig_sector.update_layout(
            margin=dict(t=50, b=20, l=20, r=20),
            legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5)
        )
        st.plotly_chart(fig_sector, use_container_width=True)
    else:
        st.info("No market valuation data available for the selected filters to show Sector Allocation.")

with v_col2:
    investor_summary = df_filtered.groupby("Investor")["Market Value"].sum().reset_index()
    investor_summary = investor_summary[investor_summary["Market Value"] > 0]
    
    if not investor_summary.empty:
        fig_investor = px.pie(
            investor_summary,
            names="Investor",
            values="Market Value",
            hole=0.45,
            title="Investor Allocation (Market Value)",
            color_discrete_sequence=px.colors.qualitative.Safe
        )
        fig_investor.update_traces(textposition='inside', textinfo='percent+label')
        fig_investor.update_layout(
            margin=dict(t=50, b=20, l=20, r=20),
            legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5)
        )
        st.plotly_chart(fig_investor, use_container_width=True)
    else:
        investor_cost_summary = df_filtered.groupby("Investor")["Cost Value"].sum().reset_index()
        investor_cost_summary = investor_cost_summary[investor_cost_summary["Cost Value"] > 0]
        if not investor_cost_summary.empty:
            fig_investor = px.pie(
                investor_cost_summary,
                names="Investor",
                values="Cost Value",
                hole=0.45,
                title="Investor Allocation (Cost Value - Valuations 0)",
                color_discrete_sequence=px.colors.qualitative.Safe
            )
            fig_investor.update_traces(textposition='inside', textinfo='percent+label')
            st.plotly_chart(fig_investor, use_container_width=True)
        else:
            st.info("No valuation or cost data available to show Investor Allocation.")

# Cost Value vs Market Value by Scheme
st.markdown("<div class='section-header'>Scheme Valuation Comparison</div>", unsafe_allow_html=True)

scheme_summary = df_filtered.groupby("Scheme Name")[["Cost Value", "Market Value"]].sum().reset_index()
scheme_summary = scheme_summary.sort_values(by="Market Value", ascending=False)

if not scheme_summary.empty and (scheme_summary["Cost Value"].sum() > 0 or scheme_summary["Market Value"].sum() > 0):
    scheme_melted = scheme_summary.melt(
        id_vars=["Scheme Name"],
        value_vars=["Cost Value", "Market Value"],
        var_name="Value Type",
        value_name="Value (INR)"
    )
    
    fig_bar = px.bar(
        scheme_melted,
        x="Scheme Name",
        y="Value (INR)",
        color="Value Type",
        barmode="group",
        title="Scheme-wise Cost vs Market Value Comparison",
        color_discrete_map={"Cost Value": "#457B9D", "Market Value": "#E76F51"},
        labels={"Value (INR)": "Value (INR)", "Scheme Name": "Mutual Fund Scheme"}
    )
    fig_bar.update_layout(
        xaxis_tickangle=-30,
        margin=dict(t=50, b=100, l=40, r=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_bar, use_container_width=True)
else:
    st.info("No data available to show Scheme Valuation Comparison.")

# Data Sheets Display
st.markdown("<div class='section-header'>Data Summary & Worksheets</div>", unsafe_allow_html=True)

tab1, tab2 = st.tabs(["📊 Final Summary View", "📄 Detailed Holdings (MF Details)"])

with tab1:
    st.markdown("##### Portfolio Summary (aggregated by Scheme)")
    agg_summary = df_filtered.groupby(["Investor", "Concat", "Scheme Name", "Sector"])[["Cost Value", "Market Value"]].sum().reset_index()
    agg_summary["Gain / Loss"] = agg_summary["Market Value"] - agg_summary["Cost Value"]
    agg_summary["ROI (%)"] = agg_summary.apply(
        lambda r: (r["Gain / Loss"] / r["Cost Value"] * 100) if r["Cost Value"] > 0 else 0.0, axis=1
    )
    
    agg_summary = agg_summary.sort_values(by="Market Value", ascending=False)
    
    display_summary = agg_summary.copy()
    display_summary["Cost Value (INR)"] = display_summary["Cost Value"].map(lambda x: f"₹{x:,.2f}")
    display_summary["Market Value (INR)"] = display_summary["Market Value"].map(lambda x: f"₹{x:,.2f}")
    display_summary["Gain / Loss"] = display_summary["Gain / Loss"].map(lambda x: f"₹{x:,.2f}")
    display_summary["ROI (%)"] = display_summary["ROI (%)"].map(lambda x: f"{x:.2f}%")
    
    cols_display = ["Investor", "Concat", "Scheme Name", "Sector", "Cost Value (INR)", "Market Value (INR)", "Gain / Loss", "ROI (%)"]
    st.dataframe(display_summary[cols_display], use_container_width=True, hide_index=True)
    
    st.markdown(f"""
    *Note: This view matches the **'Final Summary'** sheet of the Excel file. The totals represent the currently selected filters in the sidebar.*
    - **Filtered Holdings Count:** {len(agg_summary)} funds
    - **Total Invested:** ₹{total_cost:,.2f}
    - **Total Value:** ₹{total_mkt:,.2f}
    """)

with tab2:
    st.markdown("##### Detailed Transaction & Asset Records")
    display_details = df_filtered.copy()
    
    display_details["Cost Value"] = display_details["Cost Value"].map(lambda x: f"₹{x:,.2f}")
    display_details["Market Value"] = display_details["Market Value"].map(lambda x: f"₹{x:,.2f}")
    display_details["Unit Balance"] = display_details["Unit Balance"].map(lambda x: f"{x:,.3f}")
    display_details["NAV"] = display_details["NAV"].map(lambda x: f"₹{x:,.4f}" if x > 0 else "₹0.00")
    
    display_details = display_details.rename(columns={
        "Concat": "Unique ID (Concat)",
        "Scheme Name": "Scheme Name",
        "NAV Date": "NAV Date",
        "Registrar": "Registrar"
    })
    
    cols_details_show = [
        "Investor", "Unique ID (Concat)", "Scheme Name", "Sector", "PAN",
        "Cost Value", "Market Value", "Unit Balance", "NAV", "NAV Date", "Registrar"
    ]
    st.dataframe(display_details[cols_details_show], use_container_width=True, hide_index=True)
