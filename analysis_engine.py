"""
Core analysis engine - reusable logic for employee utilization analysis.
Used by both the CLI script and the Streamlit web app.
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import io

# ============================================================
# CONFIGURATION
# ============================================================
STANDARD_DAILY_HOURS = 8
STANDARD_WEEKLY_HOURS = 40
TARGET_UTILIZATION = 0.90  # 90%
TOTAL_MONTHS_IN_CYCLE = 12

MONTH_ORDER = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
               'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']


def load_raw_file(file):
    """Load and parse Raw File.xlsx from file path or file-like object"""
    df = pd.read_excel(file)
    df.columns = df.columns.str.strip()
    return df


def get_employee_list(df):
    """Get unique employee names from dataset"""
    return df['Empl Name'].unique().tolist()


def analyze_employee(df, employee_name, target_utilization=TARGET_UTILIZATION):
    """Perform full analysis for a given employee, returns monthly DataFrame"""
    emp_df = df[df['Empl Name'] == employee_name].copy()
    emp_df['Month'] = pd.Categorical(emp_df['Month'], categories=MONTH_ORDER, ordered=True)
    emp_df = emp_df.sort_values('Month')

    monthly = emp_df.groupby('Month', observed=True).agg(
        Billable_Hours=('Billable + Chargeable NB Hours', 'sum'),
        Fringe_Hours=('Fringe Hrs', 'sum'),
        Overhead_Hours=('Overhead Hrs', 'sum'),
        Expected_Hours=('Expected Hours', 'sum'),
        Total_Hours=('Total Hrs', 'sum')
    ).reset_index()

    monthly['Utilization_Pct'] = (monthly['Billable_Hours'] / monthly['Expected_Hours']) * 100
    monthly['Leave_Days'] = monthly['Fringe_Hours'] / STANDARD_DAILY_HOURS
    monthly['Cumulative_Billable'] = monthly['Billable_Hours'].cumsum()
    monthly['Cumulative_Expected'] = monthly['Expected_Hours'].cumsum()
    monthly['YTD_Utilization_Pct'] = (monthly['Cumulative_Billable'] / monthly['Cumulative_Expected']) * 100

    target_pct = target_utilization * 100
    monthly['Status_vs_Target'] = monthly['Utilization_Pct'].apply(
        lambda x: 'Above Target' if x >= target_pct else 'Below Target'
    )
    monthly['Flag'] = monthly['Utilization_Pct'].apply(
        lambda x: 'High Overtime/Burnout Risk' if x > 100 else ''
    )

    return monthly


def forecast_deficit(monthly, target_utilization=TARGET_UTILIZATION):
    """Calculate gap analysis and required future utilization"""
    total_billable = monthly['Cumulative_Billable'].iloc[-1]
    total_expected = monthly['Cumulative_Expected'].iloc[-1]
    ytd_util = (total_billable / total_expected) * 100

    months_observed = len(monthly)
    remaining_months = TOTAL_MONTHS_IN_CYCLE - months_observed
    avg_monthly_expected = monthly['Expected_Hours'].mean()
    target_ytd_hours = target_utilization * (total_expected + remaining_months * avg_monthly_expected)
    deficit_hours = target_ytd_hours - total_billable

    if remaining_months > 0:
        required_monthly_billable = deficit_hours / remaining_months
        required_monthly_util = (required_monthly_billable / avg_monthly_expected) * 100
    else:
        required_monthly_billable = 0
        required_monthly_util = 0

    return {
        'YTD_Utilization': ytd_util,
        'Total_Billable': total_billable,
        'Total_Expected': total_expected,
        'Months_Observed': months_observed,
        'Remaining_Months': remaining_months,
        'Avg_Monthly_Expected': avg_monthly_expected,
        'Target_YTD_Hours': target_ytd_hours,
        'Deficit_Hours': deficit_hours,
        'Required_Monthly_Billable': required_monthly_billable,
        'Required_Monthly_Util_Pct': required_monthly_util,
        'Target_Utilization': target_utilization,
    }


def generate_summary_text(employee_name, monthly, forecast):
    """Generate a text summary for LLM context"""
    lines = []
    lines.append(f"Employee: {employee_name}")
    lines.append(f"Analysis Period: {monthly['Month'].iloc[0]} - {monthly['Month'].iloc[-1]} 2026")
    lines.append(f"Current YTD Utilization: {forecast['YTD_Utilization']:.1f}%")
    lines.append(f"Target Baseline: 90%")
    status = 'ON TRACK' if forecast['YTD_Utilization'] >= 90 else 'BELOW TARGET'
    lines.append(f"Status: {status}")
    lines.append("")
    lines.append("Monthly Breakdown:")
    for _, row in monthly.iterrows():
        lines.append(f"  {row['Month']}: Billable={row['Billable_Hours']:.1f}h, "
                     f"Expected={row['Expected_Hours']:.1f}h, "
                     f"Util={row['Utilization_Pct']:.1f}%, "
                     f"Leave={row['Leave_Days']:.1f} days")
    lines.append("")
    lines.append(f"Total Billable Hours (YTD): {forecast['Total_Billable']:.1f}")
    lines.append(f"Total Expected Hours (YTD): {forecast['Total_Expected']:.1f}")
    lines.append(f"Leave Days Total: {monthly['Leave_Days'].sum():.1f}")
    lines.append(f"Deficit to 90%: {forecast['Deficit_Hours']:.1f} hours")
    lines.append(f"Remaining Months: {forecast['Remaining_Months']}")
    lines.append(f"Required Monthly Util for Remaining: {forecast['Required_Monthly_Util_Pct']:.1f}%")
    return "\n".join(lines)


def create_download_excel(df, employee_name):
    """Generate Excel workbook as bytes for download"""
    monthly = analyze_employee(df, employee_name)
    forecast = forecast_deficit(monthly)

    wb = Workbook()

    # Styles
    header_font = Font(bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    title_font = Font(bold=True, size=14, color="2F5496")
    subtitle_font = Font(bold=True, size=12, color="333333")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # Sheet 1: Utilization Summary
    ws1 = wb.active
    ws1.title = "Utilization Summary"
    ws1['A1'] = f"Employee Utilization Analysis - {employee_name}"
    ws1['A1'].font = title_font
    ws1.merge_cells('A1:H1')
    ws1['A2'] = "Source: Raw File.xlsx | Target Baseline: 90%"
    ws1['A2'].font = Font(italic=True, size=10, color="666666")
    ws1['A4'] = "Table 1: Current Utilization Summary"
    ws1['A4'].font = subtitle_font

    headers = ['Month', 'Billable Hrs', 'Expected Hrs', 'Utilization %',
               'YTD Util %', 'Leave Days', 'Status vs 90%', 'Flag']
    for col, h in enumerate(headers, 1):
        cell = ws1.cell(row=5, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

    for i, (_, row) in enumerate(monthly.iterrows()):
        r = 6 + i
        ws1.cell(row=r, column=1, value=str(row['Month'])).border = thin_border
        ws1.cell(row=r, column=2, value=round(row['Billable_Hours'], 1)).border = thin_border
        ws1.cell(row=r, column=3, value=round(row['Expected_Hours'], 1)).border = thin_border
        ws1.cell(row=r, column=4, value=round(row['Utilization_Pct'], 1)).border = thin_border
        ws1.cell(row=r, column=5, value=round(row['YTD_Utilization_Pct'], 1)).border = thin_border
        ws1.cell(row=r, column=6, value=round(row['Leave_Days'], 1)).border = thin_border
        ws1.cell(row=r, column=7, value=row['Status_vs_Target']).border = thin_border
        ws1.cell(row=r, column=8, value=row['Flag']).border = thin_border

        util_cell = ws1.cell(row=r, column=4)
        if row['Utilization_Pct'] > 100:
            util_cell.font = Font(color="FF4500", bold=True)
        elif row['Utilization_Pct'] >= 90:
            util_cell.font = Font(color="006400", bold=True)
        else:
            util_cell.font = Font(color="8B0000", bold=True)

    for col in range(1, 9):
        ws1.column_dimensions[chr(64 + col)].width = 18

    # Sheet 2: Deficit Forecast
    ws2 = wb.create_sheet("Deficit Forecast")
    ws2['A1'] = f"Deficit & Forecasting - {employee_name}"
    ws2['A1'].font = title_font
    ws2.merge_cells('A1:C1')
    ws2['A3'] = "Table 2: Deficit Forecast"
    ws2['A3'].font = subtitle_font

    for col, h in enumerate(['Metric', 'Value'], 1):
        cell = ws2.cell(row=4, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border

    forecast_rows = [
        ('Employee', employee_name),
        ('Current YTD Utilization %', f"{forecast['YTD_Utilization']:.1f}%"),
        ('Total Billable Hours (YTD)', f"{forecast['Total_Billable']:.1f}"),
        ('Total Expected Hours (YTD)', f"{forecast['Total_Expected']:.1f}"),
        ('Months Observed', str(forecast['Months_Observed'])),
        ('Remaining Months in Cycle', str(forecast['Remaining_Months'])),
        ('Avg Monthly Expected Hours', f"{forecast['Avg_Monthly_Expected']:.1f}"),
        ('Target Total Hours (Full Year @ 90%)', f"{forecast['Target_YTD_Hours']:.1f}"),
        ('Hour Deficit to Reach 90%', f"{forecast['Deficit_Hours']:.1f}"),
        ('Required Monthly Utilization (Remaining)', f"{forecast['Required_Monthly_Util_Pct']:.1f}%"),
    ]
    for i, (metric, value) in enumerate(forecast_rows):
        ws2.cell(row=5 + i, column=1, value=metric).border = thin_border
        ws2.cell(row=5 + i, column=2, value=value).border = thin_border

    ws2.column_dimensions['A'].width = 45
    ws2.column_dimensions['B'].width = 30

    # Sheet 3: Raw Data
    ws3 = wb.create_sheet("Raw Data")
    emp_df = df[df['Empl Name'] == employee_name].copy()
    emp_df['Month'] = pd.Categorical(emp_df['Month'], categories=MONTH_ORDER, ordered=True)
    emp_df = emp_df.sort_values(['Month', 'Week End Date'])
    for r_idx, row in enumerate(dataframe_to_rows(emp_df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws3.cell(row=r_idx, column=c_idx, value=value)
            if r_idx == 1:
                cell.font = header_font
                cell.fill = header_fill

    # Save to bytes
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()
