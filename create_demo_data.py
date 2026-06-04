"""
Generate a demo Raw File.xlsx with 6 employees showing varied utilization patterns.
This demonstrates the full power of the All Employees comparison view.
"""

import pandas as pd
import random
import os

# 6 employees with distinct utilization patterns
EMPLOYEES = [
    {
        'empl_id': 8056142, 'name': 'Ingaleshwar,Suhas Vasanth',
        'supervisor': 'Pothuri,Kavitha Raju', 'sup_id': 7510913,
        'pattern': 'consistent_high'  # Steady ~92-95%, model employee
    },
    {
        'empl_id': 1001234, 'name': 'Sharma,Priya Anand',
        'supervisor': 'Pothuri,Kavitha Raju', 'sup_id': 7510913,
        'pattern': 'improving'  # Starts low ~70%, improves to ~95%
    },
    {
        'empl_id': 2005678, 'name': 'Reddy,Karthik Venkat',
        'supervisor': 'Ingaleshwar,Suhas Vasanth', 'sup_id': 8056142,
        'pattern': 'declining'  # Starts good ~95%, declines to ~75%
    },
    {
        'empl_id': 3009876, 'name': 'Patel,Neha Rajesh',
        'supervisor': 'Pothuri,Kavitha Raju', 'sup_id': 7510913,
        'pattern': 'overtime_risk'  # Consistently >100%, burnout risk
    },
    {
        'empl_id': 4003210, 'name': 'Kumar,Arjun Deepak',
        'supervisor': 'Ingaleshwar,Suhas Vasanth', 'sup_id': 8056142,
        'pattern': 'heavy_leave'  # High leave, low utilization ~65-75%
    },
    {
        'empl_id': 5007890, 'name': 'Desai,Meera Suresh',
        'supervisor': 'Pothuri,Kavitha Raju', 'sup_id': 7510913,
        'pattern': 'borderline'  # Fluctuates around 88-92%, sometimes below
    },
]

# Week end dates for Jan-May 2026
WEEKS = {
    'Jan': ['1/3/26', '1/10/26', '1/17/26', '1/24/26', '1/31/26'],
    'Feb': ['2/7/26', '2/14/26', '2/21/26', '2/28/26'],
    'Mar': ['3/7/26', '3/14/26', '3/21/26', '3/28/26'],
    'Apr': ['4/4/26', '4/11/26', '4/18/26', '4/25/26'],
    'May': ['5/2/26', '5/9/26', '5/16/26'],
}


def generate_weeks(pattern, month, week_idx):
    """Generate billable, fringe, overhead hours for a single week based on pattern"""
    expected = 40.0

    if pattern == 'consistent_high':
        # 92-95% utilization, occasional 1 day leave
        options = [
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
            (32.0, 8.0, 0.0),  # 1 day leave
        ]
        return random.choice(options)

    elif pattern == 'improving':
        # Jan: ~70%, Feb: ~78%, Mar: ~85%, Apr: ~92%, May: ~96%
        month_profiles = {
            'Jan': [(24.0, 8.0, 8.0), (28.0, 8.0, 4.0), (32.0, 8.0, 0.0), (24.0, 16.0, 0.0)],
            'Feb': [(32.0, 8.0, 0.0), (28.0, 8.0, 4.0), (32.0, 0.0, 8.0), (36.0, 4.0, 0.0)],
            'Mar': [(36.0, 4.0, 0.0), (32.0, 8.0, 0.0), (36.0, 0.0, 4.0), (32.0, 0.0, 8.0)],
            'Apr': [(36.0, 4.0, 0.0), (40.0, 0.0, 0.0), (36.0, 0.0, 4.0), (36.0, 4.0, 0.0)],
            'May': [(40.0, 0.0, 0.0), (40.0, 0.0, 0.0), (36.0, 4.0, 0.0)],
        }
        profile = month_profiles[month]
        return profile[week_idx % len(profile)]

    elif pattern == 'declining':
        # Jan: ~96%, Feb: ~92%, Mar: ~85%, Apr: ~78%, May: ~72%
        month_profiles = {
            'Jan': [(40.0, 0.0, 0.0), (40.0, 0.0, 0.0), (36.0, 4.0, 0.0), (40.0, 0.0, 0.0)],
            'Feb': [(36.0, 4.0, 0.0), (40.0, 0.0, 0.0), (36.0, 0.0, 4.0), (36.0, 4.0, 0.0)],
            'Mar': [(32.0, 8.0, 0.0), (36.0, 0.0, 4.0), (32.0, 4.0, 4.0), (36.0, 4.0, 0.0)],
            'Apr': [(28.0, 8.0, 4.0), (32.0, 4.0, 4.0), (32.0, 8.0, 0.0), (28.0, 8.0, 4.0)],
            'May': [(24.0, 8.0, 8.0), (28.0, 8.0, 4.0), (32.0, 8.0, 0.0)],
        }
        profile = month_profiles[month]
        return profile[week_idx % len(profile)]

    elif pattern == 'overtime_risk':
        # Consistently >100%, working overtime
        options = [
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
            (40.0, 0.0, 0.0),
        ]
        # Expected is sometimes less than billable (overtime scenario handled differently)
        # We'll keep expected at 40 but billable high via consistent full weeks + no leave
        return random.choice(options)

    elif pattern == 'heavy_leave':
        # Lots of leave, low utilization
        month_profiles = {
            'Jan': [(16.0, 24.0, 0.0), (24.0, 16.0, 0.0), (32.0, 8.0, 0.0), (16.0, 16.0, 8.0), (24.0, 16.0, 0.0)],
            'Feb': [(24.0, 16.0, 0.0), (16.0, 24.0, 0.0), (32.0, 8.0, 0.0), (24.0, 8.0, 8.0)],
            'Mar': [(32.0, 8.0, 0.0), (24.0, 16.0, 0.0), (16.0, 16.0, 8.0), (24.0, 8.0, 8.0)],
            'Apr': [(24.0, 16.0, 0.0), (32.0, 8.0, 0.0), (24.0, 16.0, 0.0), (16.0, 24.0, 0.0)],
            'May': [(24.0, 16.0, 0.0), (16.0, 16.0, 8.0), (32.0, 8.0, 0.0)],
        }
        profile = month_profiles[month]
        return profile[week_idx % len(profile)]

    elif pattern == 'borderline':
        # Fluctuates 85-93%
        month_profiles = {
            'Jan': [(36.0, 4.0, 0.0), (32.0, 8.0, 0.0), (40.0, 0.0, 0.0), (36.0, 4.0, 0.0), (32.0, 4.0, 4.0)],
            'Feb': [(36.0, 0.0, 4.0), (40.0, 0.0, 0.0), (32.0, 8.0, 0.0), (36.0, 4.0, 0.0)],
            'Mar': [(36.0, 4.0, 0.0), (32.0, 4.0, 4.0), (40.0, 0.0, 0.0), (36.0, 4.0, 0.0)],
            'Apr': [(40.0, 0.0, 0.0), (36.0, 4.0, 0.0), (32.0, 8.0, 0.0), (36.0, 0.0, 4.0)],
            'May': [(36.0, 4.0, 0.0), (40.0, 0.0, 0.0), (36.0, 4.0, 0.0)],
        }
        profile = month_profiles[month]
        return profile[week_idx % len(profile)]


def build_dataset():
    """Build the full dataset"""
    rows = []
    ref_counter = 1000

    for emp in EMPLOYEES:
        for month, weeks in WEEKS.items():
            for week_idx, week_date in enumerate(weeks):
                billable, fringe, overhead = generate_weeks(emp['pattern'], month, week_idx)
                expected = 40.0
                total = expected  # Total always equals expected

                rows.append({
                    'Empl ID': emp['empl_id'],
                    'Emp_ID revised': f"0{emp['empl_id']:07d}",
                    'Company': 'IN2 (TGS India)',
                    'Empl Name': emp['name'],
                    'Week End Date': week_date,
                    'Activity Description': '',
                    'Supervisor Name': emp['supervisor'],
                    'Billable + Chargeable NB Hours': billable,
                    'Fringe Hrs': fringe,
                    'Overhead Hrs': overhead,
                    'Expected Hours': expected,
                    'Total Hrs': total,
                    'Location': 'IN',
                    'Loc Desc': 'Bangalore-EcoWorld',
                    'Emp Status': 'Active',
                    'Supervisor ID': emp['sup_id'],
                    'Emp_Ref': f"{emp['empl_id']:07d}{ref_counter:05d}",
                    'Charge Type': 'COS',
                    'Month': month,
                })
                ref_counter += 7

    return pd.DataFrame(rows)


if __name__ == "__main__":
    random.seed(42)  # Reproducible results
    df = build_dataset()

    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Raw File.xlsx")
    df.to_excel(output_path, sheet_name="Sheet1", index=False)

    print(f"Demo Raw File.xlsx created with {len(df)} rows")
    print(f"Employees ({len(EMPLOYEES)}):")
    for emp in EMPLOYEES:
        emp_df = df[df['Empl Name'] == emp['name']]
        billable = emp_df['Billable + Chargeable NB Hours'].sum()
        expected = emp_df['Expected Hours'].sum()
        util = (billable / expected) * 100
        print(f"  {emp['name']:<35} Pattern: {emp['pattern']:<18} YTD Util: {util:.1f}%")

    print(f"\nFile saved: {output_path}")
