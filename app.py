"""
HR & Operations Analytics - Streamlit Web Application
Upload Raw File.xlsx → Select Employee → View Analysis + Charts + Chat with AI
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import importlib
import analysis_engine
importlib.reload(analysis_engine)
from analysis_engine import (
    load_raw_file, get_employee_list, analyze_employee,
    forecast_deficit, generate_summary_text, create_download_excel,
    TARGET_UTILIZATION, MONTH_ORDER
)
from llm_agent import get_llm_response
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# ============================================================
# PAGE CONFIG
# ============================================================
st.set_page_config(
    page_title="HR Utilization Analytics",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ============================================================
# CUSTOM STYLING
# ============================================================
st.markdown("""
<style>
    .main-header {
        font-size: 2rem;
        font-weight: 700;
        color: #2F5496;
        margin-bottom: 0.5rem;
    }
    .sub-header {
        font-size: 1rem;
        color: #666;
        margin-bottom: 2rem;
    }
    .metric-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 1.2rem;
        border-radius: 10px;
        color: white;
        text-align: center;
    }
    .metric-value {
        font-size: 2rem;
        font-weight: 700;
    }
    .metric-label {
        font-size: 0.85rem;
        opacity: 0.9;
    }
    .status-above { color: #006400; font-weight: bold; }
    .status-below { color: #8B0000; font-weight: bold; }
</style>
""", unsafe_allow_html=True)

# ============================================================
# SIDEBAR - FILE UPLOAD
# ============================================================
with st.sidebar:
    st.image("https://img.icons8.com/fluency/48/analytics.png", width=48)
    st.markdown("## 📁 Upload Data")
    uploaded_file = st.file_uploader(
        "Upload **Raw File.xlsx**",
        type=["xlsx", "xls"],
        help="Upload the employee timesheet data file"
    )

    st.markdown("---")
    st.markdown("### 🤖 AI Provider")
    ai_provider = st.radio(
        "Select AI Chat Provider",
        options=["copilot", "openai"],
        format_func=lambda x: "🟢 GitHub Copilot (No API key needed)" if x == "copilot" else "🔵 OpenAI (Requires API key)",
        index=0,
        help="Copilot uses your existing GitHub subscription. OpenAI requires an API key in .env."
    )

    if ai_provider == "openai":
        st.caption("⚠️ Set `OPENAI_API_KEY` in `.env` file")

    st.markdown("---")
    st.markdown("### ⚙️ Settings")
    target_util_pct = st.number_input(
        "Target Utilization %",
        min_value=50,
        max_value=100,
        value=90,
        step=1,
        help="Set the target utilization baseline (default: 90%)"
    )
    TARGET_UTILIZATION_DYNAMIC = target_util_pct / 100.0
    st.markdown(f"- Standard Weekly Hours: **40h**")
    st.markdown(f"- Cycle: **12 months**")

# ============================================================
# MAIN CONTENT
# ============================================================
st.markdown('<p class="main-header">📊 HR & Operations Utilization Analytics</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Upload Raw File.xlsx to analyze employee utilization, track baselines, and forecast capacity.</p>', unsafe_allow_html=True)

if uploaded_file is None:
    st.info("👈 Upload **Raw File.xlsx** from the sidebar to get started.")
    st.markdown("""
    ### What this tool does:
    1. **Ingests** employee timesheet data from your Excel file
    2. **Analyzes** monthly utilization, leave patterns, and overhead
    3. **Forecasts** required future utilization to meet 90% target
    4. **Visualizes** trends with interactive charts
    5. **AI Chat** — ask questions about the data in natural language
    """)
    st.stop()

# ============================================================
# LOAD & VALIDATE DATA
# ============================================================
try:
    df = load_raw_file(uploaded_file)
except Exception as e:
    st.error(f"❌ Error reading file: {e}")
    st.stop()

employees = get_employee_list(df)

# ============================================================
# EMPLOYEE SELECTION
# ============================================================
st.markdown("---")

if len(employees) > 1:
    options = employees + ["📊 All Employees (Combined)"]
    selected = st.selectbox(
        "Select Employee to Analyze",
        options,
        help="Choose an individual employee or view all combined"
    )
else:
    selected = employees[0]
    st.success(f"Single employee detected: **{selected}**")

# Handle "All" selection
if selected == "📊 All Employees (Combined)":
    analyze_all = True
    employees_to_analyze = employees
else:
    analyze_all = False
    employees_to_analyze = [selected]

# ============================================================
# RUN ANALYSIS
# ============================================================

# Color palette for multi-employee charts
COLORS = ['#2F5496', '#E87722', '#7B68EE', '#28A745', '#DC3545',
          '#6F42C1', '#17A2B8', '#FFC107', '#20C997', '#E83E8C']

if analyze_all:
    # ===========================================================
    # ALL EMPLOYEES - COMPARISON VIEW
    # ===========================================================

    # Pre-compute analysis for all employees
    all_monthly = {}
    all_forecasts = {}
    for emp in employees_to_analyze:
        all_monthly[emp] = analyze_employee(df, emp, TARGET_UTILIZATION_DYNAMIC)
        all_forecasts[emp] = forecast_deficit(all_monthly[emp], TARGET_UTILIZATION_DYNAMIC)

    # ---- KPI COMPARISON METRICS ----
    st.markdown("### 📊 Team Overview")
    metric_cols = st.columns(len(employees_to_analyze))
    for i, emp in enumerate(employees_to_analyze):
        f = all_forecasts[emp]
        short_name = emp.split(",")[0] if "," in emp else emp
        with metric_cols[i]:
            ytd_val = f['YTD_Utilization']
            delta_color = "normal" if ytd_val >= target_util_pct else "inverse"
            st.metric(
                short_name,
                f"{ytd_val:.1f}%",
                delta=f"{ytd_val - target_util_pct:.1f}% vs {target_util_pct}%",
                delta_color=delta_color
            )

    st.markdown("---")

    # ---- TABLE: MONTHLY UTILIZATION COMPARISON ----
    st.markdown("### 📋 Monthly Utilization Comparison")

    # Build comparison table: Month | Emp1 Util% | Emp2 Util% | ...
    comparison_data = []
    # Get all months present across employees
    all_months_set = set()
    for emp in employees_to_analyze:
        all_months_set.update(all_monthly[emp]['Month'].astype(str).tolist())
    all_months_sorted = [m for m in MONTH_ORDER if m in all_months_set]

    for month in all_months_sorted:
        row = {'Month': month}
        for emp in employees_to_analyze:
            m_df = all_monthly[emp]
            month_row = m_df[m_df['Month'].astype(str) == month]
            short_name = emp.split(",")[0] if "," in emp else emp
            if not month_row.empty:
                row[f"{short_name} Util %"] = round(month_row['Utilization_Pct'].values[0], 1)
            else:
                row[f"{short_name} Util %"] = None
        comparison_data.append(row)

    comparison_df = pd.DataFrame(comparison_data)
    st.dataframe(comparison_df, use_container_width=True, hide_index=True)

    st.markdown("---")

    # ---- CHART: UTILIZATION TREND COMPARISON ----
    st.markdown("### 📈 Utilization Trend - All Employees")

    fig_compare = go.Figure()

    for i, emp in enumerate(employees_to_analyze):
        m_df = all_monthly[emp]
        short_name = emp.split(",")[0] if "," in emp else emp
        color = COLORS[i % len(COLORS)]

        fig_compare.add_trace(go.Scatter(
            x=m_df['Month'].astype(str),
            y=m_df['Utilization_Pct'],
            mode='lines+markers',
            name=f'{short_name}',
            line=dict(color=color, width=3),
            marker=dict(size=8)
        ))

    # Target line
    fig_compare.add_trace(go.Scatter(
        x=all_months_sorted,
        y=[target_util_pct] * len(all_months_sorted),
        mode='lines',
        name=f'{target_util_pct}% Target',
        line=dict(color='red', width=2, dash='dash')
    ))

    fig_compare.update_layout(
        yaxis_title="Utilization %",
        xaxis_title="Month",
        hovermode="x unified",
        template="plotly_white",
        height=450,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_compare, use_container_width=True)

    st.markdown("---")

    # ---- CHART: YTD CUMULATIVE COMPARISON ----
    st.markdown("### 📈 YTD Cumulative Utilization - All Employees")

    fig_ytd = go.Figure()

    for i, emp in enumerate(employees_to_analyze):
        m_df = all_monthly[emp]
        short_name = emp.split(",")[0] if "," in emp else emp
        color = COLORS[i % len(COLORS)]

        fig_ytd.add_trace(go.Scatter(
            x=m_df['Month'].astype(str),
            y=m_df['YTD_Utilization_Pct'],
            mode='lines+markers',
            name=f'{short_name} (YTD)',
            line=dict(color=color, width=2, dash='dot'),
            marker=dict(size=6)
        ))

    fig_ytd.add_trace(go.Scatter(
        x=all_months_sorted,
        y=[target_util_pct] * len(all_months_sorted),
        mode='lines',
        name=f'{target_util_pct}% Target',
        line=dict(color='red', width=2, dash='dash')
    ))

    fig_ytd.update_layout(
        yaxis_title="YTD Utilization %",
        xaxis_title="Month",
        hovermode="x unified",
        template="plotly_white",
        height=400,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_ytd, use_container_width=True)

    st.markdown("---")

    # ---- TABLE: DEFICIT FORECAST COMPARISON ----
    st.markdown("### 🎯 Deficit Forecast Comparison")

    deficit_comparison = []
    for emp in employees_to_analyze:
        f = all_forecasts[emp]
        short_name = emp.split(",")[0] if "," in emp else emp
        deficit_comparison.append({
            'Employee': short_name,
            'YTD Util %': f"{f['YTD_Utilization']:.1f}%",
            'Total Billable (YTD)': f"{f['Total_Billable']:.0f}h",
            'Total Expected (YTD)': f"{f['Total_Expected']:.0f}h",
            'Deficit to Target': f"{f['Deficit_Hours']:.1f}h",
            'Remaining Months': f['Remaining_Months'],
            'Required Monthly Util %': f"{f['Required_Monthly_Util_Pct']:.1f}%",
            'Status': '✅ On Track' if f['YTD_Utilization'] >= target_util_pct else '⚠️ Below Target'
        })

    deficit_df = pd.DataFrame(deficit_comparison)
    st.dataframe(deficit_df, use_container_width=True, hide_index=True)

    st.info("**Formula:** Required Future Utilization = (Target YTD Hours − Current Billable Hours) / (Remaining Months × Monthly Expected Hours)")

    st.markdown("---")

    # ---- CHART: LEAVE & OVERHEAD COMPARISON ----
    st.markdown("### 📊 Leave Days Comparison")

    fig_leave = go.Figure()

    for i, emp in enumerate(employees_to_analyze):
        m_df = all_monthly[emp]
        short_name = emp.split(",")[0] if "," in emp else emp
        color = COLORS[i % len(COLORS)]

        fig_leave.add_trace(go.Bar(
            x=m_df['Month'].astype(str),
            y=m_df['Leave_Days'],
            name=short_name,
            marker_color=color
        ))

    fig_leave.update_layout(
        barmode='group',
        yaxis_title="Leave Days",
        xaxis_title="Month",
        template="plotly_white",
        height=400,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_leave, use_container_width=True)

    st.markdown("---")

    # ---- INDIVIDUAL DETAILS (Expandable) ----
    st.markdown("### 👤 Individual Employee Details")

    for emp in employees_to_analyze:
        short_name = emp.split(",")[0] if "," in emp else emp
        m_df = all_monthly[emp]
        f = all_forecasts[emp]

        with st.expander(f"📄 {emp} — YTD: {f['YTD_Utilization']:.1f}%"):
            display_df = m_df[['Month', 'Billable_Hours', 'Expected_Hours',
                               'Utilization_Pct', 'YTD_Utilization_Pct',
                               'Leave_Days', 'Status_vs_Target']].copy()
            display_df.columns = ['Month', 'Billable Hrs', 'Expected Hrs', 'Util %',
                                  'YTD Util %', 'Leave Days', 'Status']
            display_df = display_df.round(1)
            st.dataframe(display_df, use_container_width=True, hide_index=True)

            # Download per employee
            excel_bytes = create_download_excel(df, emp)
            filename = f"Utilization_Analysis_{emp.replace(',', '').replace(' ', '_')}.xlsx"
            st.download_button(
                label=f"📥 Download Excel - {short_name}",
                data=excel_bytes,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{emp}"
            )

else:
    # ===========================================================
    # SINGLE EMPLOYEE VIEW
    # ===========================================================
    emp_name = employees_to_analyze[0]
    monthly = analyze_employee(df, emp_name, TARGET_UTILIZATION_DYNAMIC)
    forecast = forecast_deficit(monthly, TARGET_UTILIZATION_DYNAMIC)

    # ---- KPI METRICS ----
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        ytd_val = forecast['YTD_Utilization']
        delta_color = "normal" if ytd_val >= target_util_pct else "inverse"
        st.metric("YTD Utilization", f"{ytd_val:.1f}%",
                  delta=f"{ytd_val - target_util_pct:.1f}% vs target",
                  delta_color=delta_color)

    with col2:
        st.metric("Total Billable (YTD)", f"{forecast['Total_Billable']:.0f}h")

    with col3:
        st.metric("Leave Days Taken", f"{monthly['Leave_Days'].sum():.1f}")

    with col4:
        if forecast['Remaining_Months'] > 0:
            st.metric("Required Monthly Util",
                      f"{forecast['Required_Monthly_Util_Pct']:.1f}%",
                      help=f"Required utilization per month for remaining period to hit {target_util_pct}%")
        else:
            st.metric("Status", "Year Complete")

    # ---- TABLE 1: UTILIZATION SUMMARY ----
    st.markdown("### 📋 Table 1: Monthly Utilization Summary")

    display_df = monthly[['Month', 'Billable_Hours', 'Expected_Hours',
                          'Utilization_Pct', 'YTD_Utilization_Pct',
                          'Leave_Days', 'Status_vs_Target', 'Flag']].copy()
    display_df.columns = ['Month', 'Billable Hrs', 'Expected Hrs', 'Util %',
                          'YTD Util %', 'Leave Days', 'Status', 'Flag']
    display_df = display_df.round(1)

    st.dataframe(
        display_df.style.applymap(
            lambda v: 'color: green; font-weight: bold' if v == 'Above Target'
            else ('color: red; font-weight: bold' if v == 'Below Target' else ''),
            subset=['Status']
        ),
        use_container_width=True,
        hide_index=True
    )

    # ---- CHARTS ----
    st.markdown("### 📈 Utilization Trend")

    fig1 = go.Figure()
    fig1.add_trace(go.Scatter(
        x=monthly['Month'].astype(str),
        y=monthly['Utilization_Pct'],
        mode='lines+markers',
        name='Monthly Utilization %',
        line=dict(color='#2F5496', width=3),
        marker=dict(size=8)
    ))
    fig1.add_trace(go.Scatter(
        x=monthly['Month'].astype(str),
        y=[target_util_pct] * len(monthly),
        mode='lines',
        name=f'{target_util_pct}% Target',
        line=dict(color='red', width=2, dash='dash')
    ))
    fig1.add_trace(go.Scatter(
        x=monthly['Month'].astype(str),
        y=monthly['YTD_Utilization_Pct'],
        mode='lines+markers',
        name='YTD Cumulative %',
        line=dict(color='#7B68EE', width=2, dash='dot'),
        marker=dict(size=6)
    ))
    fig1.update_layout(
        yaxis_title="Utilization %",
        xaxis_title="Month",
        hovermode="x unified",
        template="plotly_white",
        height=400
    )
    st.plotly_chart(fig1, use_container_width=True)

    # ---- BAR CHART: Leave & Overhead ----
    st.markdown("### 📊 Hours Breakdown by Month")

    fig2 = go.Figure()
    fig2.add_trace(go.Bar(
        x=monthly['Month'].astype(str),
        y=monthly['Billable_Hours'],
        name='Billable + Chargeable NB',
        marker_color='#2F5496'
    ))
    fig2.add_trace(go.Bar(
        x=monthly['Month'].astype(str),
        y=monthly['Fringe_Hours'],
        name='Leave (Fringe)',
        marker_color='#FFA500'
    ))
    fig2.add_trace(go.Bar(
        x=monthly['Month'].astype(str),
        y=monthly['Overhead_Hours'],
        name='Overhead',
        marker_color='#DC143C'
    ))
    fig2.update_layout(
        barmode='group',
        yaxis_title="Hours",
        xaxis_title="Month",
        template="plotly_white",
        height=400
    )
    st.plotly_chart(fig2, use_container_width=True)

    # ---- TABLE 2: DEFICIT FORECAST ----
    st.markdown("### 🎯 Table 2: Deficit Forecast")

    forecast_df = pd.DataFrame([
        {'Metric': 'Current YTD Utilization', 'Value': f"{forecast['YTD_Utilization']:.1f}%"},
        {'Metric': 'Total Billable Hours (YTD)', 'Value': f"{forecast['Total_Billable']:.1f}"},
        {'Metric': 'Total Expected Hours (YTD)', 'Value': f"{forecast['Total_Expected']:.1f}"},
        {'Metric': 'Months Observed', 'Value': str(forecast['Months_Observed'])},
        {'Metric': 'Remaining Months', 'Value': str(forecast['Remaining_Months'])},
        {'Metric': f'Hour Deficit to Reach {target_util_pct}%', 'Value': f"{forecast['Deficit_Hours']:.1f}"},
        {'Metric': 'Required Monthly Util (Remaining)', 'Value': f"{forecast['Required_Monthly_Util_Pct']:.1f}%"},
    ])
    st.dataframe(forecast_df, use_container_width=True, hide_index=True)

    st.info("**Formula:** Required Future Utilization = (Target YTD Hours − Current Billable Hours) / (Remaining Months × Monthly Expected Hours)")

    # ---- DOWNLOAD BUTTON ----
    st.markdown("### 💾 Export")
    excel_bytes = create_download_excel(df, emp_name)
    filename = f"Utilization_Analysis_{emp_name.replace(',', '').replace(' ', '_')}.xlsx"
    st.download_button(
        label=f"📥 Download Excel Report - {emp_name}",
        data=excel_bytes,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# ============================================================
# AI CHAT SECTION
# ============================================================
st.markdown("---")
st.markdown("## 🤖 AI Chat - Ask Questions About the Data")

# Show which provider is active
provider_label = "GitHub Copilot" if ai_provider == "copilot" else "OpenAI"
st.caption(f"Using: **{provider_label}** — change in sidebar settings")

# Build context for the last analyzed employee (or all)
if analyze_all:
    context_parts = []
    for emp in employees_to_analyze:
        m = analyze_employee(df, emp, TARGET_UTILIZATION_DYNAMIC)
        f = forecast_deficit(m, TARGET_UTILIZATION_DYNAMIC)
        context_parts.append(generate_summary_text(emp, m, f))
    data_context = "\n\n---\n\n".join(context_parts)
else:
    emp_name = employees_to_analyze[0]
    m = analyze_employee(df, emp_name, TARGET_UTILIZATION_DYNAMIC)
    f = forecast_deficit(m, TARGET_UTILIZATION_DYNAMIC)
    data_context = generate_summary_text(emp_name, m, f)

# Chat history in session state
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []

# Display chat history
for msg in st.session_state.chat_history:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# Chat input
user_input = st.chat_input("Ask about utilization, leave patterns, forecasts...")

if user_input:
    # Show user message
    st.session_state.chat_history.append({"role": "user", "content": user_input})
    with st.chat_message("user"):
        st.markdown(user_input)

    # Get LLM response using the selected provider
    with st.chat_message("assistant"):
        with st.spinner(f"Thinking ({provider_label})..."):
            response = get_llm_response(
                user_input, data_context,
                st.session_state.chat_history[:-1],
                provider=ai_provider
            )
            st.markdown(response)

    st.session_state.chat_history.append({"role": "assistant", "content": response})
