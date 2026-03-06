"""
Analytics Portfolio Generator
Generates a multi-sheet Excel workbook showcasing data analysis capabilities.
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import random

random.seed(42)
np.random.seed(42)


def style_header(ws, row, num_cols, fill_color="1F4E79", font_color="FFFFFF"):
    """Apply consistent header styling."""
    header_font = Font(name="Calibri", bold=True, color=font_color, size=11)
    header_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border


def style_data_cells(ws, start_row, end_row, num_cols):
    """Apply consistent data cell styling."""
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    alt_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
    for row in range(start_row, end_row + 1):
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if row % 2 == 0:
                cell.fill = alt_fill


def add_title(ws, title, row=1, col=1, merge_end=6):
    """Add a styled title to a worksheet."""
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end)
    cell = ws.cell(row=row, column=col)
    cell.value = title
    cell.font = Font(name="Calibri", bold=True, size=16, color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center")


# ── Create workbook ──────────────────────────────────────────────────────────
wb = Workbook()

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1: Executive Dashboard / KPI Summary
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "Executive Dashboard"
ws1.sheet_properties.tabColor = "1F4E79"

add_title(ws1, "Executive KPI Dashboard - FY 2025", row=1, merge_end=7)

# Monthly KPIs
headers = ["Month", "Revenue ($K)", "Expenses ($K)", "Net Profit ($K)",
           "Customers", "Churn Rate (%)", "NPS Score"]
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

revenue_base = 420
data_rows = []
for i, month in enumerate(months):
    revenue = round(revenue_base + i * 35 + random.gauss(0, 20), 1)
    expenses = round(revenue * random.uniform(0.55, 0.68), 1)
    profit = round(revenue - expenses, 1)
    customers = int(12000 + i * 800 + random.gauss(0, 200))
    churn = round(random.uniform(2.1, 4.8), 1)
    nps = random.randint(62, 85)
    data_rows.append([month, revenue, expenses, profit, customers, churn, nps])

for col_idx, header in enumerate(headers, 1):
    ws1.cell(row=3, column=col_idx, value=header)
style_header(ws1, 3, len(headers))

for row_idx, row_data in enumerate(data_rows, 4):
    for col_idx, value in enumerate(row_data, 1):
        ws1.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws1, 4, 15, len(headers))

# Summary row
ws1.cell(row=16, column=1, value="TOTAL / AVG")
ws1.cell(row=16, column=1).font = Font(bold=True)
ws1.cell(row=16, column=2, value=f"=SUM(B4:B15)")
ws1.cell(row=16, column=3, value=f"=SUM(C4:C15)")
ws1.cell(row=16, column=4, value=f"=SUM(D4:D15)")
ws1.cell(row=16, column=5, value=f"=AVERAGE(E4:E15)")
ws1.cell(row=16, column=6, value=f"=AVERAGE(F4:F15)")
ws1.cell(row=16, column=7, value=f"=AVERAGE(G4:G15)")
style_header(ws1, 16, len(headers), fill_color="2E75B6")

# Revenue vs Expenses chart
chart1 = BarChart()
chart1.type = "col"
chart1.title = "Monthly Revenue vs Expenses ($K)"
chart1.y_axis.title = "Amount ($K)"
chart1.x_axis.title = "Month"
chart1.style = 10
chart1.width = 22
chart1.height = 14
cats = Reference(ws1, min_col=1, min_row=4, max_row=15)
rev_data = Reference(ws1, min_col=2, min_row=3, max_row=15)
exp_data = Reference(ws1, min_col=3, min_row=3, max_row=15)
chart1.add_data(rev_data, titles_from_data=True)
chart1.add_data(exp_data, titles_from_data=True)
chart1.set_categories(cats)
chart1.series[0].graphicalProperties.solidFill = "2E75B6"
chart1.series[1].graphicalProperties.solidFill = "ED7D31"
ws1.add_chart(chart1, "A18")

# NPS trend line chart
chart_nps = LineChart()
chart_nps.title = "NPS Score Trend"
chart_nps.y_axis.title = "NPS"
chart_nps.style = 10
chart_nps.width = 22
chart_nps.height = 14
nps_data = Reference(ws1, min_col=7, min_row=3, max_row=15)
chart_nps.add_data(nps_data, titles_from_data=True)
chart_nps.set_categories(cats)
chart_nps.series[0].graphicalProperties.line.width = 28000
ws1.add_chart(chart_nps, "A35")

for col in range(1, 8):
    ws1.column_dimensions[get_column_letter(col)].width = 16

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2: Sales Analysis
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Sales Analysis")
ws2.sheet_properties.tabColor = "2E75B6"

add_title(ws2, "Sales Performance Analysis", row=1, merge_end=8)

headers2 = ["Region", "Q1 Sales ($K)", "Q2 Sales ($K)", "Q3 Sales ($K)",
            "Q4 Sales ($K)", "Annual Total ($K)", "YoY Growth (%)", "Target Hit (%)"]
regions = ["North America", "Europe", "Asia Pacific", "Latin America", "Middle East & Africa"]

for col_idx, header in enumerate(headers2, 1):
    ws2.cell(row=3, column=col_idx, value=header)
style_header(ws2, 3, len(headers2))

for row_idx, region in enumerate(regions, 4):
    q1 = round(random.uniform(800, 2200), 1)
    q2 = round(q1 * random.uniform(1.02, 1.15), 1)
    q3 = round(q2 * random.uniform(0.95, 1.10), 1)
    q4 = round(q3 * random.uniform(1.05, 1.20), 1)
    annual = round(q1 + q2 + q3 + q4, 1)
    yoy = round(random.uniform(5, 28), 1)
    target = round(random.uniform(88, 115), 1)
    ws2.cell(row=row_idx, column=1, value=region)
    ws2.cell(row=row_idx, column=2, value=q1)
    ws2.cell(row=row_idx, column=3, value=q2)
    ws2.cell(row=row_idx, column=4, value=q3)
    ws2.cell(row=row_idx, column=5, value=q4)
    ws2.cell(row=row_idx, column=6, value=annual)
    ws2.cell(row=row_idx, column=7, value=yoy)
    ws2.cell(row=row_idx, column=8, value=target)

style_data_cells(ws2, 4, 8, len(headers2))

# Regional sales pie chart
pie = PieChart()
pie.title = "Annual Sales by Region"
pie.style = 10
pie.width = 18
pie.height = 14
pie_data = Reference(ws2, min_col=6, min_row=3, max_row=8)
pie_cats = Reference(ws2, min_col=1, min_row=4, max_row=8)
pie.add_data(pie_data, titles_from_data=True)
pie.set_categories(pie_cats)
ws2.add_chart(pie, "A11")

# Quarterly trend bar chart
bar2 = BarChart()
bar2.type = "col"
bar2.title = "Quarterly Sales by Region ($K)"
bar2.style = 10
bar2.width = 22
bar2.height = 14
cats2 = Reference(ws2, min_col=1, min_row=4, max_row=8)
for q_col in range(2, 6):
    q_data = Reference(ws2, min_col=q_col, min_row=3, max_row=8)
    bar2.add_data(q_data, titles_from_data=True)
bar2.set_categories(cats2)
ws2.add_chart(bar2, "J11")

for col in range(1, 9):
    ws2.column_dimensions[get_column_letter(col)].width = 18

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3: Customer Segmentation & Cohort Analysis
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Customer Segmentation")
ws3.sheet_properties.tabColor = "70AD47"

add_title(ws3, "Customer Segmentation & Cohort Analysis", row=1, merge_end=8)

# Segment breakdown
seg_headers = ["Segment", "Count", "Avg Revenue ($)", "Avg Lifetime (Mo)",
               "Retention (%)", "CLV ($)", "Acquisition Cost ($)", "ROI (%)"]
segments = [
    ("Enterprise", 245, 12400, 36, 94.2, 38500, 4200, 816),
    ("Mid-Market", 1320, 3800, 24, 87.5, 11200, 1800, 522),
    ("SMB", 4580, 890, 18, 72.1, 3200, 450, 611),
    ("Startup", 2100, 420, 12, 58.3, 1100, 280, 293),
    ("Individual", 8900, 120, 8, 45.6, 340, 85, 300),
]

for col_idx, header in enumerate(seg_headers, 1):
    ws3.cell(row=3, column=col_idx, value=header)
style_header(ws3, 3, len(seg_headers))

for row_idx, seg in enumerate(segments, 4):
    for col_idx, value in enumerate(seg, 1):
        ws3.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws3, 4, 8, len(seg_headers))

# CLV bar chart
clv_chart = BarChart()
clv_chart.type = "col"
clv_chart.title = "Customer Lifetime Value by Segment ($)"
clv_chart.style = 10
clv_chart.width = 20
clv_chart.height = 14
clv_cats = Reference(ws3, min_col=1, min_row=4, max_row=8)
clv_data = Reference(ws3, min_col=6, min_row=3, max_row=8)
clv_chart.add_data(clv_data, titles_from_data=True)
clv_chart.set_categories(clv_cats)
clv_chart.series[0].graphicalProperties.solidFill = "70AD47"
ws3.add_chart(clv_chart, "A10")

# Cohort retention table
add_title(ws3, "Monthly Cohort Retention Analysis", row=28, merge_end=8)
cohort_headers = ["Cohort", "Month 0", "Month 1", "Month 2", "Month 3",
                  "Month 4", "Month 5", "Month 6"]
for col_idx, header in enumerate(cohort_headers, 1):
    ws3.cell(row=30, column=col_idx, value=header)
style_header(ws3, 30, len(cohort_headers), fill_color="70AD47")

cohort_months = ["2025-Jan", "2025-Feb", "2025-Mar", "2025-Apr", "2025-May", "2025-Jun"]
for row_idx, cohort in enumerate(cohort_months, 31):
    ws3.cell(row=row_idx, column=1, value=cohort)
    retention = 100.0
    for col_idx in range(2, 9):
        ws3.cell(row=row_idx, column=col_idx, value=round(retention, 1))
        # Format as percentage-like
        decay = random.uniform(5, 15) if col_idx == 2 else random.uniform(2, 8)
        retention = max(retention - decay, 20)

style_data_cells(ws3, 31, 36, len(cohort_headers))

# Conditional formatting - color scale for retention
from openpyxl.formatting.rule import ColorScaleRule
ws3.conditional_formatting.add(
    "B31:H36",
    ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max", end_color="63BE7B"
    )
)

for col in range(1, 9):
    ws3.column_dimensions[get_column_letter(col)].width = 16

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4: Marketing Analytics
# ═══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Marketing Analytics")
ws4.sheet_properties.tabColor = "ED7D31"

add_title(ws4, "Marketing Campaign Performance", row=1, merge_end=9)

mkt_headers = ["Campaign", "Channel", "Impressions", "Clicks", "CTR (%)",
               "Conversions", "Conv Rate (%)", "Spend ($)", "CPA ($)"]
campaigns = [
    ("Spring Launch", "Google Ads", 1250000, 37500, 3.0, 1875, 5.0, 45000, 24.0),
    ("Spring Launch", "Facebook", 980000, 24500, 2.5, 1102, 4.5, 28000, 25.4),
    ("Summer Sale", "Google Ads", 1800000, 63000, 3.5, 3780, 6.0, 72000, 19.0),
    ("Summer Sale", "Email", 450000, 67500, 15.0, 5400, 8.0, 8500, 1.6),
    ("Fall Promo", "LinkedIn", 320000, 8000, 2.5, 480, 6.0, 18000, 37.5),
    ("Fall Promo", "Google Ads", 1100000, 38500, 3.5, 2310, 6.0, 52000, 22.5),
    ("Holiday Blitz", "Facebook", 2200000, 77000, 3.5, 4620, 6.0, 95000, 20.6),
    ("Holiday Blitz", "Google Ads", 1900000, 76000, 4.0, 5320, 7.0, 88000, 16.5),
    ("Holiday Blitz", "Email", 600000, 108000, 18.0, 10800, 10.0, 12000, 1.1),
    ("Retargeting", "Display", 3500000, 52500, 1.5, 2625, 5.0, 35000, 13.3),
]

for col_idx, header in enumerate(mkt_headers, 1):
    ws4.cell(row=3, column=col_idx, value=header)
style_header(ws4, 3, len(mkt_headers), fill_color="ED7D31")

for row_idx, campaign in enumerate(campaigns, 4):
    for col_idx, value in enumerate(campaign, 1):
        ws4.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws4, 4, 13, len(mkt_headers))

# CPA by campaign chart
cpa_chart = BarChart()
cpa_chart.type = "col"
cpa_chart.title = "Cost Per Acquisition by Campaign & Channel ($)"
cpa_chart.style = 10
cpa_chart.width = 24
cpa_chart.height = 14
cpa_cats = Reference(ws4, min_col=1, min_row=4, max_row=13)
cpa_data = Reference(ws4, min_col=9, min_row=3, max_row=13)
cpa_chart.add_data(cpa_data, titles_from_data=True)
cpa_chart.set_categories(cpa_cats)
cpa_chart.series[0].graphicalProperties.solidFill = "ED7D31"
ws4.add_chart(cpa_chart, "A15")

# Channel summary
add_title(ws4, "Channel Performance Summary", row=33, merge_end=5)
chan_headers = ["Channel", "Total Spend ($)", "Total Conversions", "Avg CPA ($)", "ROAS"]
for col_idx, header in enumerate(chan_headers, 1):
    ws4.cell(row=35, column=col_idx, value=header)
style_header(ws4, 35, len(chan_headers), fill_color="ED7D31")

channel_summary = [
    ("Google Ads", 257000, 13285, 19.3, 4.2),
    ("Facebook", 123000, 5722, 21.5, 3.8),
    ("Email", 20500, 16200, 1.3, 18.5),
    ("LinkedIn", 18000, 480, 37.5, 2.1),
    ("Display", 35000, 2625, 13.3, 3.0),
]
for row_idx, ch in enumerate(channel_summary, 36):
    for col_idx, value in enumerate(ch, 1):
        ws4.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws4, 36, 40, len(chan_headers))

for col in range(1, 10):
    ws4.column_dimensions[get_column_letter(col)].width = 18

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5: Financial Modeling
# ═══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Financial Model")
ws5.sheet_properties.tabColor = "FFC000"

add_title(ws5, "3-Year Financial Projection Model", row=1, merge_end=5)

fin_headers = ["Metric", "Year 1 (Actual)", "Year 2 (Projected)", "Year 3 (Projected)", "CAGR (%)"]
for col_idx, header in enumerate(fin_headers, 1):
    ws5.cell(row=3, column=col_idx, value=header)
style_header(ws5, 3, len(fin_headers), fill_color="FFC000", font_color="000000")

financial_data = [
    ("Revenue ($M)", 6.8, 9.5, 13.1, 38.8),
    ("COGS ($M)", 2.7, 3.6, 4.7, 31.9),
    ("Gross Profit ($M)", 4.1, 5.9, 8.4, 43.1),
    ("Gross Margin (%)", 60.3, 62.1, 64.1, None),
    ("Operating Expenses ($M)", 3.2, 4.1, 5.2, 27.5),
    ("  - Sales & Marketing", 1.4, 1.8, 2.2, 25.4),
    ("  - R&D", 1.2, 1.5, 1.9, 25.8),
    ("  - G&A", 0.6, 0.8, 1.1, 35.4),
    ("EBITDA ($M)", 0.9, 1.8, 3.2, 88.6),
    ("EBITDA Margin (%)", 13.2, 18.9, 24.4, None),
    ("Headcount", 48, 72, 105, 47.9),
    ("Revenue per Employee ($K)", 141.7, 131.9, 124.8, None),
    ("ARR ($M)", 7.2, 10.4, 14.8, 43.3),
    ("MRR ($K)", 600, 867, 1233, 43.3),
    ("Burn Rate ($K/mo)", -85, 42, 180, None),
]

for row_idx, row_data in enumerate(financial_data, 4):
    for col_idx, value in enumerate(row_data, 1):
        if value is not None:
            ws5.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws5, 4, 18, len(fin_headers))

# Indent sub-items
for row in range(4, 19):
    cell = ws5.cell(row=row, column=1)
    if cell.value and cell.value.startswith("  -"):
        cell.alignment = Alignment(indent=2)

# Revenue projection chart
rev_chart = BarChart()
rev_chart.type = "col"
rev_chart.title = "Revenue vs EBITDA ($M)"
rev_chart.style = 10
rev_chart.width = 20
rev_chart.height = 14

# Manual data for the chart
rev_chart_data = Reference(ws5, min_col=2, min_row=4, max_col=4, max_row=4)
ebitda_row = 12  # EBITDA row
ws5_chart_cats = Reference(ws5, min_col=2, min_row=3, max_col=4, max_row=3)

# Build a simpler chart - revenue by year
line_proj = LineChart()
line_proj.title = "3-Year Revenue & EBITDA Projection ($M)"
line_proj.style = 10
line_proj.width = 20
line_proj.height = 14
line_proj.y_axis.title = "$ Millions"

# Use row-based data
rev_ref = Reference(ws5, min_col=2, max_col=4, min_row=4, max_row=4)
ebitda_ref = Reference(ws5, min_col=2, max_col=4, min_row=12, max_row=12)
year_cats = Reference(ws5, min_col=2, max_col=4, min_row=3, max_row=3)
line_proj.add_data(rev_ref, from_rows=True, titles_from_data=False)
line_proj.add_data(ebitda_ref, from_rows=True, titles_from_data=False)
line_proj.set_categories(year_cats)
from openpyxl.chart.series import SeriesLabel
line_proj.series[0].tx = SeriesLabel(v="Revenue")
line_proj.series[1].tx = SeriesLabel(v="EBITDA")
ws5.add_chart(line_proj, "A20")

for col in range(1, 6):
    ws5.column_dimensions[get_column_letter(col)].width = 24

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 6: Statistical Analysis
# ═══════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("Statistical Analysis")
ws6.sheet_properties.tabColor = "7030A0"

add_title(ws6, "A/B Test Results & Statistical Analysis", row=1, merge_end=7)

ab_headers = ["Test Name", "Variant", "Sample Size", "Conversions",
              "Conv Rate (%)", "Lift (%)", "P-Value"]
ab_tests = [
    ("Homepage CTA Color", "Control (Blue)", 15000, 450, 3.0, "-", "-"),
    ("Homepage CTA Color", "Variant A (Green)", 15000, 525, 3.5, "+16.7", "0.018"),
    ("Homepage CTA Color", "Variant B (Red)", 15000, 480, 3.2, "+6.7", "0.312"),
    ("Pricing Page Layout", "Control (Grid)", 8000, 320, 4.0, "-", "-"),
    ("Pricing Page Layout", "Variant (Cards)", 8000, 392, 4.9, "+22.5", "0.004"),
    ("Email Subject Line", "Control (Generic)", 25000, 5500, 22.0, "-", "-"),
    ("Email Subject Line", "Variant (Personal)", 25000, 6250, 25.0, "+13.6", "0.001"),
    ("Checkout Flow", "Control (Multi-page)", 12000, 840, 7.0, "-", "-"),
    ("Checkout Flow", "Variant (Single-page)", 12000, 960, 8.0, "+14.3", "0.009"),
]

for col_idx, header in enumerate(ab_headers, 1):
    ws6.cell(row=3, column=col_idx, value=header)
style_header(ws6, 3, len(ab_headers), fill_color="7030A0")

for row_idx, test in enumerate(ab_tests, 4):
    for col_idx, value in enumerate(test, 1):
        ws6.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws6, 4, 12, len(ab_headers))

# Highlight statistically significant results
sig_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
sig_font = Font(color="006100", bold=True)
for row in [5, 8, 10, 12]:  # Significant winner rows
    for col in range(1, 8):
        ws6.cell(row=row, column=col).fill = sig_fill
        if col in [5, 6, 7]:
            ws6.cell(row=row, column=col).font = sig_font

# Descriptive statistics section
add_title(ws6, "Descriptive Statistics - User Engagement Metrics", row=15, merge_end=7)
stat_headers = ["Metric", "Mean", "Median", "Std Dev", "Min", "Max", "Skewness"]
for col_idx, header in enumerate(stat_headers, 1):
    ws6.cell(row=17, column=col_idx, value=header)
style_header(ws6, 17, len(stat_headers), fill_color="7030A0")

stats_data = [
    ("Session Duration (min)", 8.4, 6.2, 5.1, 0.5, 45.0, 1.82),
    ("Pages per Session", 4.2, 3.0, 2.8, 1.0, 22.0, 2.14),
    ("Bounce Rate (%)", 38.5, 36.0, 12.3, 8.0, 85.0, 0.67),
    ("Time to First Purchase (days)", 14.2, 8.0, 18.5, 0.0, 120.0, 2.45),
    ("Support Tickets / User", 1.8, 1.0, 2.1, 0.0, 15.0, 2.89),
]
for row_idx, stat in enumerate(stats_data, 18):
    for col_idx, value in enumerate(stat, 1):
        ws6.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws6, 18, 22, len(stat_headers))

for col in range(1, 8):
    ws6.column_dimensions[get_column_letter(col)].width = 20

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 7: Product Analytics
# ═══════════════════════════════════════════════════════════════════════════════
ws7 = wb.create_sheet("Product Analytics")
ws7.sheet_properties.tabColor = "00B0F0"

add_title(ws7, "Product Usage & Feature Analytics", row=1, merge_end=7)

feat_headers = ["Feature", "DAU", "MAU", "DAU/MAU Ratio",
                "Avg Time (min)", "Adoption (%)", "Satisfaction"]
features = [
    ("Dashboard", 8500, 15200, 0.56, 12.4, 92, 4.3),
    ("Reports Builder", 3200, 9800, 0.33, 18.7, 68, 3.8),
    ("Data Import", 2100, 7500, 0.28, 8.2, 54, 3.5),
    ("Collaboration", 4800, 11200, 0.43, 15.3, 78, 4.1),
    ("API Access", 1500, 4200, 0.36, 22.1, 32, 4.5),
    ("Mobile App", 6200, 13800, 0.45, 6.8, 85, 3.9),
    ("Integrations", 2800, 8100, 0.35, 9.5, 58, 4.0),
    ("Custom Alerts", 3900, 10500, 0.37, 3.2, 72, 4.2),
]

for col_idx, header in enumerate(feat_headers, 1):
    ws7.cell(row=3, column=col_idx, value=header)
style_header(ws7, 3, len(feat_headers), fill_color="00B0F0")

for row_idx, feat in enumerate(features, 4):
    for col_idx, value in enumerate(feat, 1):
        ws7.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws7, 4, 11, len(feat_headers))

# Feature adoption chart
adopt_chart = BarChart()
adopt_chart.type = "col"
adopt_chart.title = "Feature Adoption Rate (%)"
adopt_chart.style = 10
adopt_chart.width = 22
adopt_chart.height = 14
adopt_cats = Reference(ws7, min_col=1, min_row=4, max_row=11)
adopt_data = Reference(ws7, min_col=6, min_row=3, max_row=11)
adopt_chart.add_data(adopt_data, titles_from_data=True)
adopt_chart.set_categories(adopt_cats)
adopt_chart.series[0].graphicalProperties.solidFill = "00B0F0"
ws7.add_chart(adopt_chart, "A13")

# Funnel analysis
add_title(ws7, "Conversion Funnel Analysis", row=31, merge_end=5)
funnel_headers = ["Stage", "Users", "Conversion (%)", "Drop-off (%)", "Cumulative (%)"]
for col_idx, header in enumerate(funnel_headers, 1):
    ws7.cell(row=33, column=col_idx, value=header)
style_header(ws7, 33, len(funnel_headers), fill_color="00B0F0")

funnel = [
    ("Visit Landing Page", 100000, 100.0, 0.0, 100.0),
    ("Sign Up (Free Trial)", 22000, 22.0, 78.0, 22.0),
    ("Complete Onboarding", 15400, 70.0, 30.0, 15.4),
    ("Active Usage (Week 1)", 10780, 70.0, 30.0, 10.8),
    ("Upgrade to Paid", 3234, 30.0, 70.0, 3.2),
    ("Retained (Month 3)", 2264, 70.0, 30.0, 2.3),
]
for row_idx, stage in enumerate(funnel, 34):
    for col_idx, value in enumerate(stage, 1):
        ws7.cell(row=row_idx, column=col_idx, value=value)
style_data_cells(ws7, 34, 39, len(funnel_headers))

# Conditional formatting for funnel
ws7.conditional_formatting.add(
    "D34:D39",
    ColorScaleRule(
        start_type="min", start_color="63BE7B",
        end_type="max", end_color="F8696B"
    )
)

for col in range(1, 8):
    ws7.column_dimensions[get_column_letter(col)].width = 18

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 8: Data Quality & Methodology
# ═══════════════════════════════════════════════════════════════════════════════
ws8 = wb.create_sheet("Methodology")
ws8.sheet_properties.tabColor = "808080"

add_title(ws8, "Data Sources & Methodology Notes", row=1, merge_end=4)

method_headers = ["Category", "Description", "Source", "Notes"]
for col_idx, header in enumerate(method_headers, 1):
    ws8.cell(row=3, column=col_idx, value=header)
style_header(ws8, 3, len(method_headers), fill_color="808080")

methodology = [
    ("Revenue Data", "Monthly recurring revenue and one-time sales", "Stripe + Salesforce CRM", "Recognized on accrual basis"),
    ("Customer Metrics", "User counts, churn, NPS scores", "Product DB + Surveys", "NPS collected quarterly via email"),
    ("Marketing Data", "Campaign performance across channels", "Google Analytics + Ad Platforms", "Attribution: last-touch model"),
    ("Product Usage", "Feature adoption, DAU/MAU, session data", "Mixpanel + Internal Logging", "Excludes internal test accounts"),
    ("Financial Model", "3-year projections based on current trends", "FP&A Team Models", "Base case scenario; +-15% variance"),
    ("A/B Tests", "Controlled experiments with statistical rigor", "Internal Testing Platform", "95% confidence threshold"),
    ("Sales Pipeline", "Regional breakdown and quota attainment", "Salesforce CRM", "Fiscal year: Jan-Dec"),
]

for row_idx, method in enumerate(methodology, 4):
    for col_idx, value in enumerate(method, 1):
        cell = ws8.cell(row=row_idx, column=col_idx, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
style_data_cells(ws8, 4, 10, len(method_headers))

ws8.column_dimensions["A"].width = 20
ws8.column_dimensions["B"].width = 45
ws8.column_dimensions["C"].width = 30
ws8.column_dimensions["D"].width = 40

# Add portfolio metadata
add_title(ws8, "Portfolio Information", row=13, merge_end=4)
ws8.cell(row=15, column=1, value="Author:").font = Font(bold=True)
ws8.cell(row=15, column=2, value="Analytics Portfolio")
ws8.cell(row=16, column=1, value="Generated:").font = Font(bold=True)
ws8.cell(row=16, column=2, value=datetime.now().strftime("%B %d, %Y"))
ws8.cell(row=17, column=1, value="Tools Used:").font = Font(bold=True)
ws8.cell(row=17, column=2, value="Python (pandas, openpyxl, numpy)")
ws8.cell(row=18, column=1, value="Skills Demonstrated:").font = Font(bold=True)
ws8.cell(row=18, column=2, value="KPI Dashboards, Sales Analysis, Customer Segmentation, "
         "Marketing Analytics, Financial Modeling, A/B Testing, Product Analytics")

# ── Save workbook ────────────────────────────────────────────────────────────
output_path = "analytics_portfolio.xlsx"
wb.save(output_path)
print(f"Analytics portfolio saved to: {output_path}")
print(f"Sheets: {wb.sheetnames}")
