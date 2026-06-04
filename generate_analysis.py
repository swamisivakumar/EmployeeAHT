"""
HR & Operations Analytics Agent
Processes "Raw File.xlsx" and generates utilization analysis Excel output.
Every time this script is run with a Raw File.xlsx in the same directory,
it produces a fully formatted analysis Excel workbook.
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import sys

# ============================================================
# CONFIGURATION
# ============================================================
STANDARD_DAILY_HOURS = 8
STANDARD_WEEKLY_HOURS = 40
TARGET_UTILIZATION = 0.90  # 90%
TOTAL_MONTHS_IN_CYCLE = 12  # Full year cycle

MONTH_ORDER = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
               'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']


def load_raw_file(filepath):
    """Load and parse Raw File.xlsx"""
    df = pd.read_excel(filepath)
    df.columns = df.columns.str.strip()
    return df


def get_employee_list(df):
    """Get unique employee names from dataset"""
    return df['Empl Name'].unique().tolist()


def analyze_employee(df, employee_name):
    """Perform full analysis for a given employee"""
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

    monthly['Status_vs_Target'] = monthly['Utilization_Pct'].apply(
        lambda x: 'Above Target' if x >= 90 else 'Below Target'
    )
    monthly['Flag'] = monthly['Utilization_Pct'].apply(
        lambda x: 'High Overtime/Burnout Risk' if x > 100 else ''
    )

    return monthly


def forecast_deficit(monthly):
    """Calculate gap analysis and required future utilization"""
    total_billable = monthly['Cumulative_Billable'].iloc[-1]
    total_expected = monthly['Cumulative_Expected'].iloc[-1]
    ytd_util = (total_billable / total_expected) * 100

    months_observed = len(monthly)
    remaining_months = TOTAL_MONTHS_IN_CYCLE - months_observed
    avg_monthly_expected = monthly['Expected_Hours'].mean()
    target_ytd_hours = TARGET_UTILIZATION * (total_expected + remaining_months * avg_monthly_expected)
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
    }


def create_analysis_excel(df, employee_name, output_path):
    """Generate full analysis Excel workbook with 5 sheets"""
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

    # ========== SHEET 1: Utilization Summary ==========
    ws1 = wb.active
    ws1.title = "Utilization Summary"

    ws1['A1'] = f"Employee Utilization Analysis - {employee_name}"
    ws1['A1'].font = title_font
    ws1.merge_cells('A1:H1')

    ws1['A2'] = f"Source: Raw File.xlsx | Target Baseline: {int(TARGET_UTILIZATION*100)}%"
    ws1['A2'].font = Font(italic=True, size=10, color="666666")

    ws1['A4'] = "Table 1: Current Utilization Summary"
    ws1['A4'].font = subtitle_font

    headers = ['Month', 'Billable Hrs', 'Expected Hrs', 'Utilization %',
               'YTD Util %', 'Leave Days', 'Status vs 90% Target', 'Flag']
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

    # ========== SHEET 2: Deficit Forecast ==========
    ws2 = wb.create_sheet("Deficit Forecast")

    ws2['A1'] = f"Deficit & Forecasting Analysis - {employee_name}"
    ws2['A1'].font = title_font
    ws2.merge_cells('A1:E1')

    ws2['A3'] = "Table 2: Deficit Forecast"
    ws2['A3'].font = subtitle_font

    for col, h in enumerate(['Metric', 'Value'], 1):
        cell = ws2.cell(row=4, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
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

    formula_row = 5 + len(forecast_rows) + 2
    ws2.cell(row=formula_row, column=1, value="Formula Used:").font = subtitle_font
    ws2.cell(row=formula_row + 1, column=1,
             value="Required Future Utilization = (Target YTD Hours - Current Billable Hours) / (Remaining Months * Monthly Expected Hours)")

    ws2.column_dimensions['A'].width = 45
    ws2.column_dimensions['B'].width = 30

    # ========== SHEET 3: Charts ==========
    ws3 = wb.create_sheet("Charts")
    ws3['A1'] = f"Visualizations - {employee_name}"
    ws3['A1'].font = title_font

    # Line chart data
    ws3['A3'] = "Month"
    ws3['B3'] = "Utilization %"
    ws3['C3'] = "Target (90%)"

    for i, (_, row) in enumerate(monthly.iterrows()):
        ws3.cell(row=4 + i, column=1, value=str(row['Month']))
        ws3.cell(row=4 + i, column=2, value=round(row['Utilization_Pct'], 1))
        ws3.cell(row=4 + i, column=3, value=90.0)

    data_end_row = 3 + len(monthly)

    chart1 = LineChart()
    chart1.title = "Monthly Utilization Trend vs 90% Target"
    chart1.style = 10
    chart1.y_axis.title = "Utilization %"
    chart1.x_axis.title = "Month"
    chart1.height = 12
    chart1.width = 18

    data_ref = Reference(ws3, min_col=2, min_row=3, max_col=3, max_row=data_end_row)
    cats = Reference(ws3, min_col=1, min_row=4, max_row=data_end_row)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats)
    chart1.series[0].graphicalProperties.line.width = 25000
    chart1.series[1].graphicalProperties.line.dashStyle = "dash"
    chart1.series[1].graphicalProperties.line.solidFill = "FF0000"

    ws3.add_chart(chart1, "A" + str(data_end_row + 3))

    # Bar chart data
    bar_start_row = data_end_row + 20
    ws3.cell(row=bar_start_row, column=1, value="Month")
    ws3.cell(row=bar_start_row, column=2, value="Fringe (Leave) Hrs")
    ws3.cell(row=bar_start_row, column=3, value="Overhead Hrs")
    ws3.cell(row=bar_start_row, column=4, value="Billable + Chargeable NB Hrs")

    for i, (_, row) in enumerate(monthly.iterrows()):
        ws3.cell(row=bar_start_row + 1 + i, column=1, value=str(row['Month']))
        ws3.cell(row=bar_start_row + 1 + i, column=2, value=round(row['Fringe_Hours'], 1))
        ws3.cell(row=bar_start_row + 1 + i, column=3, value=round(row['Overhead_Hours'], 1))
        ws3.cell(row=bar_start_row + 1 + i, column=4, value=round(row['Billable_Hours'], 1))

    bar_end_row = bar_start_row + len(monthly)

    chart2 = BarChart()
    chart2.type = "col"
    chart2.grouping = "clustered"
    chart2.title = "Leave & Overhead Distribution by Month"
    chart2.y_axis.title = "Hours"
    chart2.x_axis.title = "Month"
    chart2.height = 12
    chart2.width = 18

    data_ref2 = Reference(ws3, min_col=2, min_row=bar_start_row, max_col=4, max_row=bar_end_row)
    cats2 = Reference(ws3, min_col=1, min_row=bar_start_row + 1, max_row=bar_end_row)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats2)

    ws3.add_chart(chart2, "A" + str(bar_end_row + 3))

    # ========== SHEET 4: Raw Data ==========
    ws4 = wb.create_sheet("Raw Data")
    emp_df = df[df['Empl Name'] == employee_name].copy()
    emp_df['Month'] = pd.Categorical(emp_df['Month'], categories=MONTH_ORDER, ordered=True)
    emp_df = emp_df.sort_values(['Month', 'Week End Date'])

    for r_idx, row in enumerate(dataframe_to_rows(emp_df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws4.cell(row=r_idx, column=c_idx, value=value)
            if r_idx == 1:
                cell.font = header_font
                cell.fill = header_fill

    # ========== SHEET 5: Operational Summary ==========
    ws5 = wb.create_sheet("Operational Summary")
    ws5['A1'] = "Operational Summary"
    ws5['A1'].font = title_font

    ytd_util = forecast['YTD_Utilization']
    summary_lines = [
        f"Employee: {employee_name}",
        f"Analysis Period: {monthly['Month'].iloc[0]} - {monthly['Month'].iloc[-1]} 2026",
        "",
        f"Current YTD Utilization: {ytd_util:.1f}%",
        f"Target Baseline: 90%",
        f"Status: {'ON TRACK' if ytd_util >= 90 else 'BELOW TARGET - Action Required'}",
        "",
        "Key Findings:",
        f"  - Total Billable Hours (YTD): {forecast['Total_Billable']:.1f}",
        f"  - Total Expected Hours (YTD): {forecast['Total_Expected']:.1f}",
        f"  - Total Leave Days Taken: {monthly['Leave_Days'].sum():.1f} days",
        f"  - Months with Below-Target Utilization: {(monthly['Utilization_Pct'] < 90).sum()} of {len(monthly)}",
        "",
        "Forecast:",
        f"  - Remaining months in cycle: {forecast['Remaining_Months']}",
        f"  - Hours deficit to reach 90%: {forecast['Deficit_Hours']:.1f}",
        f"  - Required monthly utilization for remaining period: {forecast['Required_Monthly_Util_Pct']:.1f}%",
        "",
        "Recommendations:",
        f"  - {'Maintain current pace.' if ytd_util >= 90 else 'Increase billable allocation and reduce overhead/leave.'}",
        "  - Review leave patterns to optimize scheduling.",
        "  - Monitor weekly billable hours to ensure consistent contribution.",
    ]

    for i, line in enumerate(summary_lines):
        ws5.cell(row=3 + i, column=1, value=line)
    ws5.column_dimensions['A'].width = 70

    # Save workbook
    wb.save(output_path)
    return monthly, forecast


def print_employee_summary(employee_name, monthly, forecast):
    """Print analysis summary to console for one employee"""
    print(f"\n{'='*60}")
    print(f"UTILIZATION SUMMARY - {employee_name}")
    print(f"{'='*60}")
    print(f"{'Month':<8} {'Billable':<12} {'Expected':<12} {'Util %':<10} {'YTD %':<10} {'Status'}")
    print(f"{'-'*65}")
    for _, row in monthly.iterrows():
        print(f"{str(row['Month']):<8} {row['Billable_Hours']:<12.1f} "
              f"{row['Expected_Hours']:<12.1f} {row['Utilization_Pct']:<10.1f} "
              f"{row['YTD_Utilization_Pct']:<10.1f} {row['Status_vs_Target']}")

    print(f"\n  DEFICIT FORECAST:")
    print(f"  Current YTD Utilization: {forecast['YTD_Utilization']:.1f}%")
    print(f"  Deficit to 90% target: {forecast['Deficit_Hours']:.1f} hours")
    print(f"  Required monthly util for remaining {forecast['Remaining_Months']} months: "
          f"{forecast['Required_Monthly_Util_Pct']:.1f}%")


# ============================================================
# MAIN EXECUTION
# ============================================================
if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    input_path = os.path.join(script_dir, "Raw File.xlsx")

    if not os.path.exists(input_path):
        print("ERROR: 'Raw File.xlsx' not found in the script directory.")
        print(f"Please place 'Raw File.xlsx' in: {script_dir}")
        sys.exit(1)

    print(f"Loading data from: {input_path}")
    df = load_raw_file(input_path)

    # Step 1: Employee Validation
    employees = get_employee_list(df)
    print(f"\nEmployees found in dataset: {len(employees)}")

    if len(employees) > 1:
        print("\nMultiple employees detected in the dataset:")
        for i, name in enumerate(employees, 1):
            print(f"  {i}. {name}")
        all_option = len(employees) + 1
        print(f"  {all_option}. All (combined report)")

        print(f"\nSelect an option (1-{all_option}):")
        choice = input("Your choice: ").strip()

        if choice.isdigit() and 1 <= int(choice) <= len(employees):
            # Single employee selected
            selected = employees[int(choice) - 1]
            print(f"\nAnalyzing: {selected}")
            print("=" * 60)
            output_filename = f"Utilization_Analysis_{selected.replace(',', '').replace(' ', '_')}.xlsx"
            output_path = os.path.join(script_dir, output_filename)
            monthly, forecast = create_analysis_excel(df, selected, output_path)
            print_employee_summary(selected, monthly, forecast)
            print(f"\n  Excel saved: {output_path}")

        elif choice == str(all_option):
            # All employees - combined report
            print("\nGenerating combined report for all employees...")
            output_path = os.path.join(script_dir, "Utilization_Analysis_All_Employees.xlsx")

            wb = Workbook()
            wb.remove(wb.active)  # Remove default sheet

            for emp_idx, emp_name in enumerate(employees):
                print(f"  Processing: {emp_name}")
                monthly = analyze_employee(df, emp_name)
                forecast = forecast_deficit(monthly)

                # Create a short sheet name (Excel limits to 31 chars)
                short_name = emp_name.split(",")[0][:20] if "," in emp_name else emp_name[:25]
                sheet_name = f"{emp_idx+1}_{short_name}"

                # --- Styles ---
                header_font = Font(bold=True, size=11, color="FFFFFF")
                header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
                title_font = Font(bold=True, size=14, color="2F5496")
                subtitle_font = Font(bold=True, size=12, color="333333")
                thin_border = Border(
                    left=Side(style='thin'), right=Side(style='thin'),
                    top=Side(style='thin'), bottom=Side(style='thin')
                )

                ws = wb.create_sheet(sheet_name)

                # Title
                ws['A1'] = f"Employee Utilization Analysis - {emp_name}"
                ws['A1'].font = title_font
                ws.merge_cells('A1:H1')

                ws['A2'] = f"Source: Raw File.xlsx | Target Baseline: 90%"
                ws['A2'].font = Font(italic=True, size=10, color="666666")

                # Table 1: Utilization Summary
                ws['A4'] = "Table 1: Current Utilization Summary"
                ws['A4'].font = subtitle_font

                headers = ['Month', 'Billable Hrs', 'Expected Hrs', 'Utilization %',
                           'YTD Util %', 'Leave Days', 'Status vs 90%', 'Flag']
                for col, h in enumerate(headers, 1):
                    cell = ws.cell(row=5, column=col, value=h)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center')
                    cell.border = thin_border

                for i, (_, row) in enumerate(monthly.iterrows()):
                    r = 6 + i
                    ws.cell(row=r, column=1, value=str(row['Month'])).border = thin_border
                    ws.cell(row=r, column=2, value=round(row['Billable_Hours'], 1)).border = thin_border
                    ws.cell(row=r, column=3, value=round(row['Expected_Hours'], 1)).border = thin_border
                    ws.cell(row=r, column=4, value=round(row['Utilization_Pct'], 1)).border = thin_border
                    ws.cell(row=r, column=5, value=round(row['YTD_Utilization_Pct'], 1)).border = thin_border
                    ws.cell(row=r, column=6, value=round(row['Leave_Days'], 1)).border = thin_border
                    ws.cell(row=r, column=7, value=row['Status_vs_Target']).border = thin_border
                    ws.cell(row=r, column=8, value=row['Flag']).border = thin_border

                    util_cell = ws.cell(row=r, column=4)
                    if row['Utilization_Pct'] > 100:
                        util_cell.font = Font(color="FF4500", bold=True)
                    elif row['Utilization_Pct'] >= 90:
                        util_cell.font = Font(color="006400", bold=True)
                    else:
                        util_cell.font = Font(color="8B0000", bold=True)

                # Table 2: Deficit Forecast
                gap_row = 6 + len(monthly) + 2
                ws.cell(row=gap_row, column=1, value="Table 2: Deficit Forecast").font = subtitle_font

                forecast_data = [
                    ('Current YTD Utilization %', f"{forecast['YTD_Utilization']:.1f}%"),
                    ('Hour Deficit to Reach 90%', f"{forecast['Deficit_Hours']:.1f}"),
                    ('Remaining Months', str(forecast['Remaining_Months'])),
                    ('Required Monthly Util (Remaining)', f"{forecast['Required_Monthly_Util_Pct']:.1f}%"),
                ]
                for i, (metric, value) in enumerate(forecast_data):
                    ws.cell(row=gap_row + 1 + i, column=1, value=metric).border = thin_border
                    ws.cell(row=gap_row + 1 + i, column=2, value=value).border = thin_border

                for col in range(1, 9):
                    ws.column_dimensions[chr(64 + col)].width = 18

                print_employee_summary(emp_name, monthly, forecast)

            wb.save(output_path)
            print(f"\n{'='*60}")
            print(f"Combined Excel saved: {output_path}")
            sheet_names = [f"{i+1}_{e.split(chr(44))[0][:20]}" for i, e in enumerate(employees)]
            print(f"Sheets: {', '.join(sheet_names)}")

        else:
            print("\nWrong entry. Please select a valid option from the list.")
            sys.exit(1)

    else:
        # Single employee - proceed automatically
        selected = employees[0]
        print(f"\nSingle employee detected. Proceeding with: {selected}")
        print("=" * 60)

        output_filename = f"Utilization_Analysis_{selected.replace(',', '').replace(' ', '_')}.xlsx"
        output_path = os.path.join(script_dir, output_filename)
        monthly, forecast = create_analysis_excel(df, selected, output_path)
        print_employee_summary(selected, monthly, forecast)
        print(f"\n  Excel saved: {output_path}")

    print(f"\nSheets: Utilization Summary | Deficit Forecast | Charts | Raw Data | Operational Summary")
    print(f"\nWould you like to run what-if scenarios or export additional reports?")
