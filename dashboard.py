"""
Insightify R1 — Interactive & Dynamic Excel Dashboard
=====================================================
Creates a multi-sheet Excel dashboard with native Excel charts,
Excel Tables with filters, conditional formatting, and summary KPIs.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import (
    ScatterChart, BarChart, PieChart, Reference, Series
)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.trendline import Trendline
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, DataBarRule, ColorScaleRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart.series import DataPoint
from openpyxl.drawing.fill import PatternFillProperties, ColorChoice
import os

WORK_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(WORK_DIR)

# ============================================================
# LOAD CLEANED DATA
# ============================================================
df = pd.read_csv('round1_cleaned.csv')
print(f"Loaded cleaned data: {df.shape}")

wb = Workbook()

# ============================================================
# COLOR PALETTE & STYLES
# ============================================================
DARK_BLUE = "1F4E79"
MED_BLUE = "2E75B6"
LIGHT_BLUE = "D6E4F0"
ACCENT_GREEN = "548235"
ACCENT_ORANGE = "ED7D31"
ACCENT_RED = "C00000"
WHITE = "FFFFFF"
LIGHT_GRAY = "F2F2F2"
DARK_GRAY = "404040"

header_font = Font(bold=True, color=WHITE, size=11, name='Calibri')
header_fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type='solid')
subheader_font = Font(bold=True, color=DARK_BLUE, size=11, name='Calibri')
title_font = Font(bold=True, color=DARK_BLUE, size=16, name='Calibri')
kpi_value_font = Font(bold=True, color=DARK_BLUE, size=22, name='Calibri')
kpi_label_font = Font(bold=True, color=DARK_GRAY, size=10, name='Calibri')
kpi_fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type='solid')
section_font = Font(bold=True, color=WHITE, size=13, name='Calibri')
section_fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type='solid')
thin_border = Border(
    left=Side(style='thin', color='B4C6E7'),
    right=Side(style='thin', color='B4C6E7'),
    top=Side(style='thin', color='B4C6E7'),
    bottom=Side(style='thin', color='B4C6E7')
)

def style_header_row(ws, row, max_col):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border

def auto_width(ws, min_width=10, max_width=25):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        lengths = [len(str(cell.value or '')) for cell in col]
        ws.column_dimensions[letter].width = max(min_width, min(max(lengths) + 3, max_width))

def write_section_header(ws, row, col, text, span=4):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = section_font
    cell.fill = section_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
        for c in range(col, col + span):
            ws.cell(row=row, column=c).fill = section_fill
            ws.cell(row=row, column=c).border = thin_border

def write_kpi_card(ws, row, col, label, value, fmt=None):
    """Write a KPI card spanning 2 rows x 2 cols"""
    # Value cell
    val_cell = ws.cell(row=row, column=col, value=value)
    val_cell.font = kpi_value_font
    val_cell.fill = kpi_fill
    val_cell.alignment = Alignment(horizontal='center', vertical='center')
    val_cell.border = thin_border
    if fmt:
        val_cell.number_format = fmt
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
    for c in range(col, col + 2):
        ws.cell(row=row, column=c).fill = kpi_fill
        ws.cell(row=row, column=c).border = thin_border

    # Label cell
    lbl_cell = ws.cell(row=row + 1, column=col, value=label)
    lbl_cell.font = kpi_label_font
    lbl_cell.fill = kpi_fill
    lbl_cell.alignment = Alignment(horizontal='center', vertical='center')
    lbl_cell.border = thin_border
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
    for c in range(col, col + 2):
        ws.cell(row=row + 1, column=c).fill = kpi_fill
        ws.cell(row=row + 1, column=c).border = thin_border


# ============================================================
# SHEET 1: CLEANED DATA (with Excel Table + Filters)
# ============================================================
ws_data = wb.active
ws_data.title = "Cleaned Data"
ws_data.sheet_properties.tabColor = DARK_BLUE

# Write headers
cols = list(df.columns)
for i, col_name in enumerate(cols, 1):
    ws_data.cell(row=1, column=i, value=col_name)
style_header_row(ws_data, 1, len(cols))

# Write data
for r_idx, row in enumerate(df.itertuples(index=False), 2):
    for c_idx, val in enumerate(row, 1):
        cell = ws_data.cell(row=r_idx, column=c_idx, value=val)
        cell.border = thin_border
        cell.alignment = Alignment(vertical='center')
        if r_idx % 2 == 0:
            cell.fill = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type='solid')

# Create Excel Table with filters
table_ref = f"A1:{get_column_letter(len(cols))}{len(df)+1}"
tab = Table(displayName="CleanedData", ref=table_ref)
tab.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False
)
ws_data.add_table(tab)
auto_width(ws_data)

# Conditional formatting on rating column (column 4)
ws_data.conditional_formatting.add(
    f"D2:D{len(df)+1}",
    ColorScaleRule(start_type='min', start_color='F8696B',
                   mid_type='percentile', mid_value=50, mid_color='FFEB84',
                   end_type='max', end_color='63BE7B')
)

# Data bars on votes column (column 5)
ws_data.conditional_formatting.add(
    f"E2:E{len(df)+1}",
    DataBarRule(start_type='min', end_type='max', color=MED_BLUE)
)

ws_data.freeze_panes = 'A2'
print("Sheet 1: Cleaned Data — done")


# ============================================================
# SHEET 2: DASHBOARD (KPIs + Summary)
# ============================================================
ws_dash = wb.create_sheet("Dashboard", 0)  # Make it the first sheet
ws_dash.sheet_properties.tabColor = ACCENT_GREEN

# Title
ws_dash.merge_cells('A1:L1')
title_cell = ws_dash['A1']
title_cell.value = "INSIGHTIFY — Restaurant Analytics Dashboard"
title_cell.font = Font(bold=True, color=WHITE, size=20, name='Calibri')
title_cell.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type='solid')
title_cell.alignment = Alignment(horizontal='center', vertical='center')
for c in range(1, 13):
    ws_dash.cell(row=1, column=c).fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type='solid')
ws_dash.row_dimensions[1].height = 45

# Subtitle
ws_dash.merge_cells('A2:L2')
sub = ws_dash['A2']
sub.value = "Bangalore Restaurant Market Analysis  |  Data: 844 Restaurants  |  8 Locations  |  7 Restaurant Types"
sub.font = Font(italic=True, color=DARK_BLUE, size=11, name='Calibri')
sub.alignment = Alignment(horizontal='center')

# --- KPI ROW ---
ws_dash.row_dimensions[4].height = 40
ws_dash.row_dimensions[5].height = 25

total_restaurants = len(df)
avg_rating = df['rating'].mean()
avg_cost = df['cost_for_two'].mean()
online_pct = (df['online_order'] == 'Yes').mean() * 100
high_rated_pct = df['high_rated'].mean() * 100
total_votes = df['num_votes'].sum()

write_kpi_card(ws_dash, 4, 1, "Total Restaurants", total_restaurants)
write_kpi_card(ws_dash, 4, 3, "Avg Rating", round(avg_rating, 2), '0.00')
write_kpi_card(ws_dash, 4, 5, "Avg Cost for Two", f"₹{avg_cost:.0f}")
write_kpi_card(ws_dash, 4, 7, "Online Order %", f"{online_pct:.0f}%")
write_kpi_card(ws_dash, 4, 9, "High Rated (4+) %", f"{high_rated_pct:.0f}%")
write_kpi_card(ws_dash, 4, 11, "Total Votes", f"{total_votes:,}")


# ============================================================
# SHEET 3: MARKET & PRICING
# ============================================================
ws_mp = wb.create_sheet("Market & Pricing")
ws_mp.sheet_properties.tabColor = MED_BLUE

# --- 3a: Cost vs Rating scatter ---
write_section_header(ws_mp, 1, 1, "1. THE PRICING SWEET SPOT: Cost for Two vs Rating", 6)

# Write scatter data
ws_mp.cell(row=2, column=1, value="Cost for Two").font = subheader_font
ws_mp.cell(row=2, column=2, value="Rating").font = subheader_font
for i, (cost, rating) in enumerate(zip(df['cost_for_two'], df['rating']), 3):
    ws_mp.cell(row=i, column=1, value=cost)
    ws_mp.cell(row=i, column=2, value=rating)

data_end = len(df) + 2
chart1 = ScatterChart()
chart1.title = f"Cost for Two vs Rating (r = {df['cost_for_two'].corr(df['rating']):.3f})"
chart1.x_axis.title = "Cost for Two (₹)"
chart1.y_axis.title = "Rating"
chart1.style = 13
chart1.width = 22
chart1.height = 14
x_vals = Reference(ws_mp, min_col=1, min_row=3, max_row=data_end)
y_vals = Reference(ws_mp, min_col=2, min_row=3, max_row=data_end)
series1 = Series(y_vals, x_vals, title="Restaurants")
series1.graphicalProperties.scatter_style = "lineMarker"
series1.trendline = Trendline(trendlineType='linear', dispRSqr=True, dispEq=True)
chart1.series.append(series1)
ws_mp.add_chart(chart1, "D2")

# --- 3b: Cost by Location (Whitefield vs Koramangala + all) ---
row_start = data_end + 3
write_section_header(ws_mp, row_start, 1, "2. COST DISTRIBUTION BY LOCATION", 6)

loc_stats = df.groupby('location')['cost_for_two'].agg(['mean', 'median', 'min', 'max', 'std']).round(0)
loc_stats = loc_stats.sort_values('mean', ascending=False)

ws_mp.cell(row=row_start + 1, column=1, value="Location").font = subheader_font
ws_mp.cell(row=row_start + 1, column=2, value="Avg Cost").font = subheader_font
ws_mp.cell(row=row_start + 1, column=3, value="Median Cost").font = subheader_font
ws_mp.cell(row=row_start + 1, column=4, value="Min Cost").font = subheader_font
ws_mp.cell(row=row_start + 1, column=5, value="Max Cost").font = subheader_font

for i, (loc, stats) in enumerate(loc_stats.iterrows(), row_start + 2):
    ws_mp.cell(row=i, column=1, value=loc)
    ws_mp.cell(row=i, column=2, value=stats['mean'])
    ws_mp.cell(row=i, column=3, value=stats['median'])
    ws_mp.cell(row=i, column=4, value=stats['min'])
    ws_mp.cell(row=i, column=5, value=stats['max'])
    # Highlight Whitefield and Koramangala
    if loc in ['Whitefield', 'Koramangala']:
        for c in range(1, 6):
            ws_mp.cell(row=i, column=c).fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
            ws_mp.cell(row=i, column=c).font = Font(bold=True)

loc_end = row_start + 1 + len(loc_stats)

chart2 = BarChart()
chart2.type = "col"
chart2.title = "Average Cost for Two by Location"
chart2.y_axis.title = "Cost (₹)"
chart2.style = 10
chart2.width = 22
chart2.height = 14
cats = Reference(ws_mp, min_col=1, min_row=row_start + 2, max_row=loc_end)
vals = Reference(ws_mp, min_col=2, min_row=row_start + 1, max_row=loc_end)
chart2.add_data(vals, titles_from_data=True)
chart2.set_categories(cats)
chart2.shape = 4
ws_mp.add_chart(chart2, f"D{row_start + 1}")

# --- 3c: Online Order Price Comparison ---
row_start2 = loc_end + 18
write_section_header(ws_mp, row_start2, 1, "3. PRICE OF ONLINE CONVENIENCE", 6)

oo_stats = df.groupby('online_order')['cost_for_two'].agg(['mean', 'median', 'count']).round(0)
ws_mp.cell(row=row_start2 + 1, column=1, value="Online Order").font = subheader_font
ws_mp.cell(row=row_start2 + 1, column=2, value="Avg Cost").font = subheader_font
ws_mp.cell(row=row_start2 + 1, column=3, value="Median Cost").font = subheader_font
ws_mp.cell(row=row_start2 + 1, column=4, value="Count").font = subheader_font

for i, (key, stats) in enumerate(oo_stats.iterrows(), row_start2 + 2):
    ws_mp.cell(row=i, column=1, value=key)
    ws_mp.cell(row=i, column=2, value=stats['mean'])
    ws_mp.cell(row=i, column=3, value=stats['median'])
    ws_mp.cell(row=i, column=4, value=stats['count'])

oo_end = row_start2 + 1 + len(oo_stats)

chart3 = BarChart()
chart3.type = "col"
chart3.title = "Avg Cost: Online Order (Yes vs No)"
chart3.y_axis.title = "Avg Cost (₹)"
chart3.style = 10
chart3.width = 18
chart3.height = 12
cats3 = Reference(ws_mp, min_col=1, min_row=row_start2 + 2, max_row=oo_end)
vals3 = Reference(ws_mp, min_col=2, min_row=row_start2 + 1, max_row=oo_end)
chart3.add_data(vals3, titles_from_data=True)
chart3.set_categories(cats3)
ws_mp.add_chart(chart3, f"D{row_start2 + 1}")

auto_width(ws_mp)
print("Sheet 3: Market & Pricing — done")


# ============================================================
# SHEET 4: POPULARITY ANALYSIS
# ============================================================
ws_pop = wb.create_sheet("Popularity Analysis")
ws_pop.sheet_properties.tabColor = ACCENT_ORANGE

# --- 4a: Votes vs Rating ---
write_section_header(ws_pop, 1, 1, "1. THE HYPE FACTOR: Votes vs Rating", 6)

ws_pop.cell(row=2, column=1, value="Votes").font = subheader_font
ws_pop.cell(row=2, column=2, value="Rating").font = subheader_font
for i, (votes, rating) in enumerate(zip(df['num_votes'], df['rating']), 3):
    ws_pop.cell(row=i, column=1, value=votes)
    ws_pop.cell(row=i, column=2, value=rating)

pop_end = len(df) + 2

chart4 = ScatterChart()
chart4.title = f"Votes vs Rating — Hype Factor (r = {df['num_votes'].corr(df['rating']):.3f})"
chart4.x_axis.title = "Number of Votes"
chart4.y_axis.title = "Rating"
chart4.style = 13
chart4.width = 22
chart4.height = 14
x4 = Reference(ws_pop, min_col=1, min_row=3, max_row=pop_end)
y4 = Reference(ws_pop, min_col=2, min_row=3, max_row=pop_end)
s4 = Series(y4, x4, title="Restaurants")
s4.trendline = Trendline(trendlineType='linear', dispRSqr=True, dispEq=True)
chart4.series.append(s4)
ws_pop.add_chart(chart4, "D2")

# --- 4b: Cuisine Diversity vs Rating ---
row_start3 = pop_end + 3
write_section_header(ws_pop, row_start3, 1, "2. CUISINE DIVERSITY VS RATING", 6)

df['cuisine_cat'] = df['cuisine_count'].apply(
    lambda x: '1 (Single)' if x == 1 else ('2 Cuisines' if x == 2 else '3+ Cuisines')
)
cuisine_stats = df.groupby('cuisine_cat')['rating'].agg(['mean', 'median', 'std', 'count']).round(2)
order = ['1 (Single)', '2 Cuisines', '3+ Cuisines']
cuisine_stats = cuisine_stats.reindex(order)

ws_pop.cell(row=row_start3 + 1, column=1, value="Cuisine Category").font = subheader_font
ws_pop.cell(row=row_start3 + 1, column=2, value="Avg Rating").font = subheader_font
ws_pop.cell(row=row_start3 + 1, column=3, value="Median Rating").font = subheader_font
ws_pop.cell(row=row_start3 + 1, column=4, value="Std Dev").font = subheader_font
ws_pop.cell(row=row_start3 + 1, column=5, value="Count").font = subheader_font

for i, (cat, stats) in enumerate(cuisine_stats.iterrows(), row_start3 + 2):
    ws_pop.cell(row=i, column=1, value=cat)
    ws_pop.cell(row=i, column=2, value=stats['mean'])
    ws_pop.cell(row=i, column=3, value=stats['median'])
    ws_pop.cell(row=i, column=4, value=stats['std'])
    ws_pop.cell(row=i, column=5, value=stats['count'])

cuis_end = row_start3 + 1 + len(cuisine_stats)

chart5 = BarChart()
chart5.type = "col"
chart5.title = "Avg Rating by Cuisine Diversity"
chart5.y_axis.title = "Avg Rating"
chart5.y_axis.scaling.min = 2.5
chart5.y_axis.scaling.max = 4.5
chart5.style = 10
chart5.width = 18
chart5.height = 12
cats5 = Reference(ws_pop, min_col=1, min_row=row_start3 + 2, max_row=cuis_end)
vals5 = Reference(ws_pop, min_col=2, min_row=row_start3 + 1, max_row=cuis_end)
chart5.add_data(vals5, titles_from_data=True)
chart5.set_categories(cats5)
ws_pop.add_chart(chart5, f"D{row_start3 + 1}")

# Also add rating distribution by cuisine count (detailed)
row_start3b = cuis_end + 18
write_section_header(ws_pop, row_start3b, 1, "RATING DISTRIBUTION BY CUISINE COUNT", 6)
cuisine_detail = df.groupby('cuisine_count')['rating'].agg(['mean', 'count']).round(2)
ws_pop.cell(row=row_start3b + 1, column=1, value="# Cuisines").font = subheader_font
ws_pop.cell(row=row_start3b + 1, column=2, value="Avg Rating").font = subheader_font
ws_pop.cell(row=row_start3b + 1, column=3, value="Count").font = subheader_font
for i, (cnt, stats) in enumerate(cuisine_detail.iterrows(), row_start3b + 2):
    ws_pop.cell(row=i, column=1, value=cnt)
    ws_pop.cell(row=i, column=2, value=stats['mean'])
    ws_pop.cell(row=i, column=3, value=stats['count'])
cd_end = row_start3b + 1 + len(cuisine_detail)

chart5b = BarChart()
chart5b.type = "col"
chart5b.title = "Avg Rating by Exact Cuisine Count"
chart5b.y_axis.title = "Avg Rating"
chart5b.y_axis.scaling.min = 3.0
chart5b.y_axis.scaling.max = 4.0
chart5b.style = 10
chart5b.width = 18
chart5b.height = 12
cats5b = Reference(ws_pop, min_col=1, min_row=row_start3b + 2, max_row=cd_end)
vals5b = Reference(ws_pop, min_col=2, min_row=row_start3b + 1, max_row=cd_end)
chart5b.add_data(vals5b, titles_from_data=True)
chart5b.set_categories(cats5b)
ws_pop.add_chart(chart5b, f"D{row_start3b + 1}")

auto_width(ws_pop)
print("Sheet 4: Popularity Analysis — done")


# ============================================================
# SHEET 5: GEOGRAPHICAL TRENDS
# ============================================================
ws_geo = wb.create_sheet("Geographical Trends")
ws_geo.sheet_properties.tabColor = ACCENT_GREEN

# --- 5a: Foodie Hubs ---
write_section_header(ws_geo, 1, 1, "1. FOODIE HUBS: High-Rated (4.0+) Restaurants by Location", 8)

high_by_loc = df[df['high_rated']].groupby('location').size().sort_values(ascending=False)
total_by_loc = df.groupby('location').size()
pct_high = ((high_by_loc / total_by_loc) * 100).round(1)

ws_geo.cell(row=2, column=1, value="Location").font = subheader_font
ws_geo.cell(row=2, column=2, value="High Rated Count").font = subheader_font
ws_geo.cell(row=2, column=3, value="Total Restaurants").font = subheader_font
ws_geo.cell(row=2, column=4, value="% High Rated").font = subheader_font
ws_geo.cell(row=2, column=5, value="Avg Rating").font = subheader_font

avg_by_loc = df.groupby('location')['rating'].mean().round(2)

for i, loc in enumerate(high_by_loc.index, 3):
    ws_geo.cell(row=i, column=1, value=loc)
    ws_geo.cell(row=i, column=2, value=int(high_by_loc[loc]))
    ws_geo.cell(row=i, column=3, value=int(total_by_loc[loc]))
    ws_geo.cell(row=i, column=4, value=pct_high[loc])
    ws_geo.cell(row=i, column=5, value=avg_by_loc[loc])

geo_end = 2 + len(high_by_loc)

# Bar chart: count of high rated
chart6 = BarChart()
chart6.type = "col"
chart6.title = "Foodie Hubs: Count of High-Rated (4.0+) Restaurants"
chart6.y_axis.title = "Count"
chart6.style = 10
chart6.width = 22
chart6.height = 14
cats6 = Reference(ws_geo, min_col=1, min_row=3, max_row=geo_end)
vals6 = Reference(ws_geo, min_col=2, min_row=2, max_row=geo_end)
chart6.add_data(vals6, titles_from_data=True)
chart6.set_categories(cats6)
chart6.legend = None
ws_geo.add_chart(chart6, "G2")

# Percentage chart
chart6b = BarChart()
chart6b.type = "col"
chart6b.title = "% of Restaurants That Are High-Rated (4.0+)"
chart6b.y_axis.title = "Percentage (%)"
chart6b.style = 10
chart6b.width = 22
chart6b.height = 14
vals6b = Reference(ws_geo, min_col=4, min_row=2, max_row=geo_end)
chart6b.add_data(vals6b, titles_from_data=True)
chart6b.set_categories(cats6)
chart6b.legend = None
ws_geo.add_chart(chart6b, "G18")

# --- 5b: Indiranagar Service Types ---
row_geo2 = geo_end + 3
write_section_header(ws_geo, row_geo2, 1, "2. SERVICE TYPE DISTRIBUTION IN INDIRANAGAR", 6)

indi = df[df['location'] == 'Indiranagar']
svc_counts = indi['service_type'].value_counts()

ws_geo.cell(row=row_geo2 + 1, column=1, value="Service Type").font = subheader_font
ws_geo.cell(row=row_geo2 + 1, column=2, value="Count").font = subheader_font
ws_geo.cell(row=row_geo2 + 1, column=3, value="Percentage").font = subheader_font

for i, (svc, cnt) in enumerate(svc_counts.items(), row_geo2 + 2):
    ws_geo.cell(row=i, column=1, value=svc)
    ws_geo.cell(row=i, column=2, value=int(cnt))
    ws_geo.cell(row=i, column=3, value=round(cnt / len(indi) * 100, 1))

svc_end = row_geo2 + 1 + len(svc_counts)

chart7 = PieChart()
chart7.title = "Indiranagar: Service Type Distribution"
chart7.style = 10
chart7.width = 18
chart7.height = 14
cats7 = Reference(ws_geo, min_col=1, min_row=row_geo2 + 2, max_row=svc_end)
vals7 = Reference(ws_geo, min_col=2, min_row=row_geo2 + 1, max_row=svc_end)
chart7.add_data(vals7, titles_from_data=True)
chart7.set_categories(cats7)
chart7.dataLabels = DataLabelList()
chart7.dataLabels.showPercent = True
chart7.dataLabels.showCatName = True
ws_geo.add_chart(chart7, f"G{row_geo2 + 1}")

# --- 5c: Service type heatmap (all locations) ---
row_geo3 = svc_end + 3
write_section_header(ws_geo, row_geo3, 1, "SERVICE TYPE BY LOCATION (FULL BREAKDOWN)", 10)

cross = pd.crosstab(df['location'], df['service_type'])
cross = cross.sort_index()

# Write column headers
ws_geo.cell(row=row_geo3 + 1, column=1, value="Location").font = subheader_font
for j, stype in enumerate(cross.columns, 2):
    ws_geo.cell(row=row_geo3 + 1, column=j, value=stype).font = subheader_font

for i, (loc, row_data) in enumerate(cross.iterrows(), row_geo3 + 2):
    ws_geo.cell(row=i, column=1, value=loc)
    for j, val in enumerate(row_data, 2):
        ws_geo.cell(row=i, column=j, value=int(val))

cross_end_row = row_geo3 + 1 + len(cross)
cross_end_col = 1 + len(cross.columns)

# Color scale on the heatmap
ws_geo.conditional_formatting.add(
    f"B{row_geo3 + 2}:{get_column_letter(cross_end_col)}{cross_end_row}",
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='BDD7EE',
                   end_type='max', end_color='2E75B6')
)

auto_width(ws_geo)
print("Sheet 5: Geographical Trends — done")


# ============================================================
# SHEET 6: OPERATIONAL INSIGHTS
# ============================================================
ws_ops = wb.create_sheet("Operational Insights")
ws_ops.sheet_properties.tabColor = ACCENT_RED

# --- 6a: Table Booking Impact on Votes ---
write_section_header(ws_ops, 1, 1, "1. IMPACT OF TABLE BOOKING ON ENGAGEMENT (VOTES)", 6)

tb_stats = df.groupby('table_booking')['num_votes'].agg(['mean', 'median', 'sum', 'count']).round(0)

ws_ops.cell(row=2, column=1, value="Table Booking").font = subheader_font
ws_ops.cell(row=2, column=2, value="Avg Votes").font = subheader_font
ws_ops.cell(row=2, column=3, value="Median Votes").font = subheader_font
ws_ops.cell(row=2, column=4, value="Total Votes").font = subheader_font
ws_ops.cell(row=2, column=5, value="Restaurant Count").font = subheader_font

for i, (key, stats) in enumerate(tb_stats.iterrows(), 3):
    ws_ops.cell(row=i, column=1, value=key)
    ws_ops.cell(row=i, column=2, value=stats['mean'])
    ws_ops.cell(row=i, column=3, value=stats['median'])
    ws_ops.cell(row=i, column=4, value=stats['sum'])
    ws_ops.cell(row=i, column=5, value=stats['count'])

tb_end = 2 + len(tb_stats)

chart8 = BarChart()
chart8.type = "col"
chart8.title = "Avg Votes: Table Booking (Yes vs No)"
chart8.y_axis.title = "Avg Votes"
chart8.style = 10
chart8.width = 18
chart8.height = 12
cats8 = Reference(ws_ops, min_col=1, min_row=3, max_row=tb_end)
vals8 = Reference(ws_ops, min_col=2, min_row=2, max_row=tb_end)
chart8.add_data(vals8, titles_from_data=True)
chart8.set_categories(cats8)
chart8.legend = None
ws_ops.add_chart(chart8, "G2")

# Also show avg rating by table booking
chart8b = BarChart()
chart8b.type = "col"
chart8b.title = "Median Votes: Table Booking (Yes vs No)"
chart8b.y_axis.title = "Median Votes"
chart8b.style = 10
chart8b.width = 18
chart8b.height = 12
vals8b = Reference(ws_ops, min_col=3, min_row=2, max_row=tb_end)
chart8b.add_data(vals8b, titles_from_data=True)
chart8b.set_categories(cats8)
chart8b.legend = None
ws_ops.add_chart(chart8b, "G16")

# --- 6b: Rating Consistency across Top 5 Chains ---
row_ops2 = tb_end + 32
write_section_header(ws_ops, row_ops2, 1, "2. RATING CONSISTENCY ACROSS TOP 5 CHAINS", 8)

top5 = df['restaurant_name'].value_counts().head(5).index.tolist()
chain_df = df[df['restaurant_name'].isin(top5)]
chain_stats = chain_df.groupby('restaurant_name')['rating'].agg(
    ['mean', 'median', 'std', 'min', 'max', 'count']
).round(2)
chain_stats = chain_stats.reindex(top5)

ws_ops.cell(row=row_ops2 + 1, column=1, value="Chain").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=2, value="Avg Rating").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=3, value="Median").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=4, value="Std Dev").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=5, value="Min").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=6, value="Max").font = subheader_font
ws_ops.cell(row=row_ops2 + 1, column=7, value="# Branches").font = subheader_font

for i, (chain, stats) in enumerate(chain_stats.iterrows(), row_ops2 + 2):
    ws_ops.cell(row=i, column=1, value=chain)
    ws_ops.cell(row=i, column=2, value=stats['mean'])
    ws_ops.cell(row=i, column=3, value=stats['median'])
    ws_ops.cell(row=i, column=4, value=stats['std'])
    ws_ops.cell(row=i, column=5, value=stats['min'])
    ws_ops.cell(row=i, column=6, value=stats['max'])
    ws_ops.cell(row=i, column=7, value=int(stats['count']))
    # Conditional highlight for highest std dev
    if stats['std'] == chain_stats['std'].max():
        for c in range(1, 8):
            ws_ops.cell(row=i, column=c).fill = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')

chain_end = row_ops2 + 1 + len(chain_stats)

# Bar chart: avg rating with error indication via range (min to max)
chart9 = BarChart()
chart9.type = "col"
chart9.title = "Average Rating by Chain"
chart9.y_axis.title = "Rating"
chart9.y_axis.scaling.min = 2.0
chart9.y_axis.scaling.max = 5.0
chart9.style = 10
chart9.width = 22
chart9.height = 14
cats9 = Reference(ws_ops, min_col=1, min_row=row_ops2 + 2, max_row=chain_end)
vals9 = Reference(ws_ops, min_col=2, min_row=row_ops2 + 1, max_row=chain_end)
chart9.add_data(vals9, titles_from_data=True)
chart9.set_categories(cats9)
chart9.legend = None
ws_ops.add_chart(chart9, f"G{row_ops2 + 1}")

# Std deviation comparison
chart9b = BarChart()
chart9b.type = "col"
chart9b.title = "Rating Variability (Std Dev) — Lower = More Consistent"
chart9b.y_axis.title = "Standard Deviation"
chart9b.style = 10
chart9b.width = 22
chart9b.height = 14
vals9b = Reference(ws_ops, min_col=4, min_row=row_ops2 + 1, max_row=chain_end)
chart9b.add_data(vals9b, titles_from_data=True)
chart9b.set_categories(cats9)
chart9b.legend = None
ws_ops.add_chart(chart9b, f"G{row_ops2 + 17}")

# --- 6c: Additional — Rating by Restaurant Type ---
row_ops3 = chain_end + 35
write_section_header(ws_ops, row_ops3, 1, "BONUS: RATING & COST BY RESTAURANT TYPE", 6)

rt_stats = df.groupby('restaurant_type').agg(
    avg_rating=('rating', 'mean'),
    avg_cost=('cost_for_two', 'mean'),
    count=('rating', 'count')
).round(2).sort_values('avg_rating', ascending=False)

ws_ops.cell(row=row_ops3 + 1, column=1, value="Restaurant Type").font = subheader_font
ws_ops.cell(row=row_ops3 + 1, column=2, value="Avg Rating").font = subheader_font
ws_ops.cell(row=row_ops3 + 1, column=3, value="Avg Cost").font = subheader_font
ws_ops.cell(row=row_ops3 + 1, column=4, value="Count").font = subheader_font

for i, (rt, stats) in enumerate(rt_stats.iterrows(), row_ops3 + 2):
    ws_ops.cell(row=i, column=1, value=rt)
    ws_ops.cell(row=i, column=2, value=stats['avg_rating'])
    ws_ops.cell(row=i, column=3, value=stats['avg_cost'])
    ws_ops.cell(row=i, column=4, value=int(stats['count']))

rt_end = row_ops3 + 1 + len(rt_stats)

chart10 = BarChart()
chart10.type = "bar"
chart10.title = "Average Rating by Restaurant Type"
chart10.x_axis.title = "Avg Rating"
chart10.style = 10
chart10.width = 22
chart10.height = 12
cats10 = Reference(ws_ops, min_col=1, min_row=row_ops3 + 2, max_row=rt_end)
vals10 = Reference(ws_ops, min_col=2, min_row=row_ops3 + 1, max_row=rt_end)
chart10.add_data(vals10, titles_from_data=True)
chart10.set_categories(cats10)
chart10.legend = None
ws_ops.add_chart(chart10, f"G{row_ops3 + 1}")

auto_width(ws_ops)
print("Sheet 6: Operational Insights — done")


# ============================================================
# SHEET 7: SUMMARY / KEY FINDINGS
# ============================================================
ws_sum = wb.create_sheet("Key Findings")
ws_sum.sheet_properties.tabColor = "7030A0"

ws_sum.merge_cells('A1:H1')
ws_sum['A1'].value = "KEY FINDINGS & INSIGHTS"
ws_sum['A1'].font = Font(bold=True, color=WHITE, size=18, name='Calibri')
ws_sum['A1'].fill = PatternFill(start_color='7030A0', end_color='7030A0', fill_type='solid')
ws_sum['A1'].alignment = Alignment(horizontal='center')
for c in range(1, 9):
    ws_sum.cell(row=1, column=c).fill = PatternFill(start_color='7030A0', end_color='7030A0', fill_type='solid')
ws_sum.row_dimensions[1].height = 40

findings = [
    ("MARKET & PRICING DYNAMICS", [
        f"1. Pricing Sweet Spot: Very weak correlation (r = {df['cost_for_two'].corr(df['rating']):.3f}) — higher cost does NOT guarantee higher ratings.",
        f"2. Whitefield (₹{df[df['location']=='Whitefield']['cost_for_two'].mean():.0f} avg) is more expensive than Koramangala (₹{df[df['location']=='Koramangala']['cost_for_two'].mean():.0f} avg).",
        f"3. Online ordering restaurants are slightly cheaper (₹{df[df['online_order']=='Yes']['cost_for_two'].mean():.0f}) vs non-online (₹{df[df['online_order']=='No']['cost_for_two'].mean():.0f}).",
    ]),
    ("POPULARITY DEEP DIVES", [
        f"4. Hype Factor: Near-zero correlation (r = {df['num_votes'].corr(df['rating']):.3f}) — high votes ≠ high rating.",
        f"5. Cuisine Diversity: Single-cuisine avg ({df[df['cuisine_count']==1]['rating'].mean():.2f}) ≈ 3+ cuisines avg ({df[df['cuisine_count']>=3]['rating'].mean():.2f}) — no significant difference.",
    ]),
    ("GEOGRAPHICAL TRENDS", [
        f"6. Top Foodie Hub: Indiranagar ({int(high_by_loc.iloc[0])} high-rated restaurants), followed by Jayanagar ({int(high_by_loc.iloc[1])}).",
        f"7. In Indiranagar, the most common service types are Pubs & Bars ({svc_counts.iloc[0]}) and Dine-out ({svc_counts.iloc[1]}).",
    ]),
    ("OPERATIONAL INSIGHTS", [
        f"8. Table Booking Impact: Restaurants with bookings avg {tb_stats.loc['Yes','mean']:.0f} votes vs {tb_stats.loc['No','mean']:.0f} without — minimal difference.",
        f"9. Most Consistent Chain: {chain_stats['std'].idxmin()} (σ={chain_stats['std'].min():.2f}). Most Variable: {chain_stats['std'].idxmax()} (σ={chain_stats['std'].max():.2f}).",
    ]),
]

row = 3
for section, items in findings:
    ws_sum.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    cell = ws_sum.cell(row=row, column=1, value=section)
    cell.font = Font(bold=True, color=WHITE, size=12, name='Calibri')
    cell.fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type='solid')
    for c in range(1, 9):
        ws_sum.cell(row=row, column=c).fill = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type='solid')
    row += 1
    for item in items:
        ws_sum.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        cell = ws_sum.cell(row=row, column=1, value=item)
        cell.font = Font(size=11, name='Calibri')
        cell.alignment = Alignment(wrap_text=True)
        ws_sum.row_dimensions[row].height = 30
        row += 1
    row += 1  # spacing

ws_sum.column_dimensions['A'].width = 100
print("Sheet 7: Key Findings — done")


# ============================================================
# SAVE WORKBOOK
# ============================================================
output_path = os.path.join(WORK_DIR, 'Insightify_Dashboard.xlsx')
wb.save(output_path)
print(f"\n{'='*60}")
print(f"DASHBOARD SAVED: {output_path}")
print(f"Sheets: {wb.sheetnames}")
print(f"{'='*60}")
