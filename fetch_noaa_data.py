import requests
import json
import os
import tempfile
from datetime import datetime
from collections import defaultdict
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image

# Fetch data from ACIS API
url = "https://data.rcc-acis.org/StnData"
params = {
    "sid": "KSOW",
    "sdate": "2001-07-01",
    "edate": "2026-03-31",
    "elems": "maxt,mint,avgt,pcpn,hdd,cdd,snow,snwd",
    "output": "json"
}

print("Fetching data from NOAA ACIS API...")
response = requests.get(url, params=params, timeout=60)
response.raise_for_status()
result = response.json()

station_name = result["meta"]["name"]
print(f"Station: {station_name}")
print(f"Total records: {len(result['data'])}")

# Create Excel workbook
wb = Workbook()
ws = wb.active
ws.title = "Show Low Muni AP Climate Data"

# Header styling
header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
sub_header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)
center_align = Alignment(horizontal="center", vertical="center")

# Title row
ws.merge_cells("A1:I1")
ws["A1"] = f"NOWData - Daily Climate Data: {station_name}, AZ (KSOW)"
ws["A1"].font = Font(bold=True, size=14)
ws["A1"].alignment = Alignment(horizontal="center")

# Merged header row (row 3)
ws.merge_cells("B3:D3")
ws["B3"] = "Temperature (°F)"
ws["B3"].font = header_font
ws["B3"].fill = header_fill
ws["B3"].alignment = center_align

for col in ["E", "F", "G", "H", "I"]:
    ws[f"{col}3"].fill = header_fill
    ws[f"{col}3"].font = header_font
    ws[f"{col}3"].alignment = center_align

ws["A3"] = "Date"
ws["A3"].font = header_font
ws["A3"].fill = header_fill
ws["A3"].alignment = center_align
ws["E3"] = "Precip (in)"
ws["F3"] = "HDD"
ws["G3"] = "CDD"
ws["H3"] = "New Snow (in)"
ws["I3"] = "Snow Depth (in)"

# Sub-header row (row 4)
sub_headers = ["", "Max", "Min", "Avg", "", "", "", "", ""]
for i, h in enumerate(sub_headers, 1):
    cell = ws.cell(row=4, column=i, value=h)
    cell.font = Font(bold=True, color="FFFFFF", size=10)
    cell.fill = sub_header_fill
    cell.alignment = center_align
    cell.border = thin_border

# Also style row 3 borders
for col_idx in range(1, 10):
    ws.cell(row=3, column=col_idx).border = thin_border

# Write data rows
row_num = 5
skipped = 0
for record in result["data"]:
    date_str = record[0]
    maxt = record[1]
    mint = record[2]
    avgt = record[3]
    pcpn = record[4]
    hdd = record[5]
    cdd = record[6]
    snow = record[7]
    snwd = record[8]

    # Write the row
    ws.cell(row=row_num, column=1, value=date_str).alignment = center_align

    # Convert numeric values, keep "M" (missing) and "T" (trace) as strings
    for col_idx, val in enumerate([maxt, mint, avgt, pcpn, hdd, cdd, snow, snwd], 2):
        cell = ws.cell(row=row_num, column=col_idx)
        if val in ("M", "T", "S"):
            cell.value = val
        else:
            try:
                cell.value = float(val)
                if cell.value == int(cell.value):
                    cell.value = int(cell.value)
            except (ValueError, TypeError):
                cell.value = val
        cell.alignment = center_align
        cell.border = thin_border

    ws.cell(row=row_num, column=1).border = thin_border
    row_num += 1

# Set column widths
ws.column_dimensions["A"].width = 14
for col in ["B", "C", "D", "E", "F", "G", "H", "I"]:
    ws.column_dimensions[col].width = 14

# Legend
legend_row = row_num + 1
legend_font = Font(bold=True, size=11)
ws.cell(row=legend_row, column=1, value="Legend:").font = legend_font
ws.cell(row=legend_row + 1, column=1, value="M").font = Font(bold=True)
ws.cell(row=legend_row + 1, column=2, value="Missing data - value not available or not reported")
ws.cell(row=legend_row + 2, column=1, value="T").font = Font(bold=True)
ws.cell(row=legend_row + 2, column=2, value="Trace - measurable amount too small to record (less than 0.01\" for precip, less than 0.1\" for snow)")
ws.merge_cells(start_row=legend_row + 1, start_column=2, end_row=legend_row + 1, end_column=5)
ws.merge_cells(start_row=legend_row + 2, start_column=2, end_row=legend_row + 2, end_column=9)

# --- Year-Overlay Charts (all years on day-of-year 1–365 axis) ---
tmpdir = tempfile.mkdtemp()
print("Generating year-overlay charts...")

# Build per-year day-of-year data
from matplotlib.cm import get_cmap

def _to_float(v):
    if v in ("M", "T", "S"):
        return None
    try:
        return float(v)
    except (ValueError, TypeError):
        return None

overlay_data = defaultdict(lambda: {"doy": [], "maxt": [], "mint": [], "avgt": [], "pcpn": []})
for record in result["data"]:
    dt = datetime.strptime(record[0], "%Y-%m-%d")
    yr = dt.year
    doy = dt.timetuple().tm_yday
    overlay_data[yr]["doy"].append(doy)
    overlay_data[yr]["maxt"].append(_to_float(record[1]))
    overlay_data[yr]["mint"].append(_to_float(record[2]))
    overlay_data[yr]["avgt"].append(_to_float(record[3]))
    overlay_data[yr]["pcpn"].append(_to_float(record[4]))

overlay_years = sorted(overlay_data.keys())
cmap = get_cmap("tab20")
n_years = len(overlay_years)
year_colors = {y: cmap(i / max(n_years - 1, 1)) for i, y in enumerate(overlay_years)}

overlay_features = [
    ("maxt", "Max Temperature", "Temperature (°F)"),
    ("mint", "Min Temperature", "Temperature (°F)"),
    ("pcpn", "Precipitation", "Precipitation (in)"),
]

ovs = wb.create_sheet(title="Year Overlay")
ovs.sheet_properties.tabColor = "7030A0"

ovs.merge_cells("A1:N1")
ovs["A1"] = "Show Low Muni AP — Year-over-Year Overlay (Day of Year 1–365)"
ovs["A1"].font = Font(bold=True, size=14)
ovs["A1"].alignment = Alignment(horizontal="center")

ov_positions = ["A3", "A30", "A57", "A84", "A111", "A138"]
ov_i = 0

# Month label positions for x-axis
month_starts = [1, 32, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335]
month_labels = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

for key, label, ylabel in overlay_features:
    # --- Trend (line) overlay ---
    fig, ax = plt.subplots(figsize=(18, 5.5))
    for yr in overlay_years:
        doys = overlay_data[yr]["doy"]
        vals = overlay_data[yr][key]
        clean = [(d, v) for d, v in zip(doys, vals) if v is not None]
        if not clean:
            continue
        cd, cv = zip(*clean)
        ax.plot(cd, cv, color=year_colors[yr], linewidth=0.6, alpha=0.6, label=str(yr))
    ax.set_title(f"{label} — Daily Trend by Year (overlaid)", fontsize=14, fontweight="bold")
    ax.set_xlabel("Day of Year")
    ax.set_ylabel(ylabel)
    ax.set_xlim(1, 366)
    ax.set_xticks(month_starts)
    ax.set_xticklabels(month_labels)
    ax.grid(True, alpha=0.3)
    ax.legend(loc="upper left", fontsize=7, ncol=7, framealpha=0.8)
    plt.tight_layout()
    tp = os.path.join(tmpdir, f"overlay_{key}_trend.png")
    fig.savefig(tp, dpi=130)
    plt.close(fig)
    img = Image(tp)
    img.width = 1200
    img.height = 380
    ovs.add_image(img, ov_positions[ov_i])
    ov_i += 1

    # --- Scatter overlay ---
    fig, ax = plt.subplots(figsize=(18, 5.5))
    for yr in overlay_years:
        doys = overlay_data[yr]["doy"]
        vals = overlay_data[yr][key]
        clean = [(d, v) for d, v in zip(doys, vals) if v is not None]
        if not clean:
            continue
        cd, cv = zip(*clean)
        ax.scatter(cd, cv, color=year_colors[yr], s=6, alpha=0.5, label=str(yr))
    # Average line per day-of-year
    doy_vals = defaultdict(list)
    for yr in overlay_years:
        for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr][key]):
            if v is not None:
                if key == "pcpn" and v == 0:
                    continue
                doy_vals[d].append(v)
    avg_doys = sorted(doy_vals.keys())
    avg_vals = [np.mean(doy_vals[d]) for d in avg_doys]
    ax.plot(avg_doys, avg_vals, color="black", linewidth=2.5, alpha=0.9, label="Average", zorder=10)
    ax.set_title(f"{label} — Daily Scatter by Year (overlaid)", fontsize=14, fontweight="bold")
    ax.set_xlabel("Day of Year")
    ax.set_ylabel(ylabel)
    ax.set_xlim(1, 366)
    ax.set_xticks(month_starts)
    ax.set_xticklabels(month_labels)
    ax.grid(True, alpha=0.3)
    ax.legend(loc="upper left", fontsize=7, ncol=7, framealpha=0.8)
    plt.tight_layout()
    sp = os.path.join(tmpdir, f"overlay_{key}_scatter.png")
    fig.savefig(sp, dpi=130)
    plt.close(fig)
    img = Image(sp)
    img.width = 1200
    img.height = 380
    ovs.add_image(img, ov_positions[ov_i])
    ov_i += 1

print("Year-overlay charts done.")

# --- Combined Chart Sheet: Bar (Precip) + Line (Max/Min Temp) per year overlaid on DOY 1–365 ---
print("Generating combined bar+line charts...")

cws = wb.create_sheet(title="Combined Overlay")
cws.sheet_properties.tabColor = "ED7D31"

cws.merge_cells("A1:N1")
cws["A1"] = "Show Low Muni AP — Precipitation (Bar) & Temperature (Line) by Year (Day of Year 1–365)"
cws["A1"].font = Font(bold=True, size=14)
cws["A1"].alignment = Alignment(horizontal="center")

# One chart per year
chart_row = 3
for yi, yr in enumerate(overlay_years):
    doys = overlay_data[yr]["doy"]
    maxt_vals = overlay_data[yr]["maxt"]
    mint_vals = overlay_data[yr]["mint"]
    pcpn_vals = overlay_data[yr]["pcpn"]

    # Clean data per feature
    maxt_clean = {d: v for d, v in zip(doys, maxt_vals) if v is not None}
    mint_clean = {d: v for d, v in zip(doys, mint_vals) if v is not None}
    pcpn_clean = {d: v for d, v in zip(doys, pcpn_vals) if v is not None}

    all_doys = sorted(set(list(maxt_clean.keys()) + list(mint_clean.keys()) + list(pcpn_clean.keys())))
    if not all_doys:
        continue

    fig, ax1 = plt.subplots(figsize=(18, 5))

    # Bar chart for precipitation on primary y-axis
    pcpn_x = [d for d in all_doys if d in pcpn_clean]
    pcpn_y = [pcpn_clean[d] for d in pcpn_x]
    ax1.bar(pcpn_x, pcpn_y, color="#81C784", alpha=0.7, width=1.0, label="Precipitation")
    ax1.set_xlabel("Day of Year")
    ax1.set_ylabel("Precipitation (in)", color="#2E7D32")
    ax1.tick_params(axis="y", labelcolor="#2E7D32")
    ax1.set_xlim(1, 366)
    ax1.set_xticks(month_starts)
    ax1.set_xticklabels(month_labels)

    # Line graphs for temperature on secondary y-axis
    ax2 = ax1.twinx()
    maxt_x = sorted(maxt_clean.keys())
    maxt_y = [maxt_clean[d] for d in maxt_x]
    mint_x = sorted(mint_clean.keys())
    mint_y = [mint_clean[d] for d in mint_x]
    ax2.plot(maxt_x, maxt_y, color="#D32F2F", linewidth=1.0, alpha=0.85, label="Max Temp")
    ax2.plot(mint_x, mint_y, color="#1565C0", linewidth=1.0, alpha=0.85, label="Min Temp")
    ax2.set_ylabel("Temperature (°F)", color="#333333")
    ax2.tick_params(axis="y", labelcolor="#333333")

    # Combined legend
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=9, framealpha=0.8)

    ax1.set_title(f"{yr} — Daily Precipitation (Bar) & Max/Min Temperature (Line)", fontsize=14, fontweight="bold")
    ax1.grid(True, alpha=0.2)
    plt.tight_layout()

    cp = os.path.join(tmpdir, f"combined_{yr}.png")
    fig.savefig(cp, dpi=130)
    plt.close(fig)

    img = Image(cp)
    img.width = 1200
    img.height = 380
    cws.add_image(img, f"A{chart_row}")
    chart_row += 25

print("Combined charts done.")

# --- All-Years-Overlaid Combined Chart: Precip bars + Max/Min Temp lines on DOY 1–365 ---
print("Generating all-years-overlaid combined chart...")

aws = wb.create_sheet(title="All Years Combined")
aws.sheet_properties.tabColor = "0070C0"

aws.merge_cells("A1:N1")
aws["A1"] = "Show Low Muni AP — All Years Overlaid: Precipitation (Bar) & Max/Min Temperature (Line)"
aws["A1"].font = Font(bold=True, size=14)
aws["A1"].alignment = Alignment(horizontal="center")

fig, ax1 = plt.subplots(figsize=(22, 8))

# Bar width offset per year so bars don't fully stack
bar_width = 0.8 / n_years

for yi, yr in enumerate(overlay_years):
    doys = overlay_data[yr]["doy"]
    pcpn_vals = overlay_data[yr]["pcpn"]
    pcpn_clean = [(d, v) for d, v in zip(doys, pcpn_vals) if v is not None]
    if pcpn_clean:
        pd, pv = zip(*pcpn_clean)
        offsets = [d + (yi - n_years / 2) * bar_width for d in pd]
        ax1.bar(offsets, pv, width=bar_width, color=year_colors[yr], alpha=0.5)

ax1.set_xlabel("Day of Year", fontsize=12)
ax1.set_ylabel("Precipitation (in)", color="#2E7D32", fontsize=12)
ax1.tick_params(axis="y", labelcolor="#2E7D32")
ax1.set_xlim(1, 366)
ax1.set_xticks(month_starts)
ax1.set_xticklabels(month_labels)

# Average Precipitation line (solid green)
doy_pcpn_avg = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["pcpn"]):
        if v is not None and v != 0:
            doy_pcpn_avg[d].append(v)
avg_pcpn_doys = sorted(doy_pcpn_avg.keys())
avg_pcpn_vals = [np.mean(doy_pcpn_avg[d]) for d in avg_pcpn_doys]
ax1.plot(avg_pcpn_doys, avg_pcpn_vals, color="#2E7D32", linewidth=2.5, alpha=0.95, zorder=10)

# Temperature lines on secondary axis
ax2 = ax1.twinx()
for yi, yr in enumerate(overlay_years):
    doys = overlay_data[yr]["doy"]
    maxt_vals = overlay_data[yr]["maxt"]
    mint_vals = overlay_data[yr]["mint"]

    maxt_clean = [(d, v) for d, v in zip(doys, maxt_vals) if v is not None]
    mint_clean = [(d, v) for d, v in zip(doys, mint_vals) if v is not None]

    if maxt_clean:
        md, mv = zip(*maxt_clean)
        ax2.plot(md, mv, color=year_colors[yr], linewidth=0.5, alpha=0.5)
    if mint_clean:
        nd, nv = zip(*mint_clean)
        ax2.plot(nd, nv, color=year_colors[yr], linewidth=0.5, alpha=0.5, linestyle="--")

ax2.set_ylabel("Temperature (°F)", color="#333333", fontsize=12)
ax2.tick_params(axis="y", labelcolor="#333333")

# Average Max Temp line (solid red)
doy_maxt_avg = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["maxt"]):
        if v is not None:
            doy_maxt_avg[d].append(v)
avg_maxt_doys = sorted(doy_maxt_avg.keys())
avg_maxt_vals = [np.mean(doy_maxt_avg[d]) for d in avg_maxt_doys]
ax2.plot(avg_maxt_doys, avg_maxt_vals, color="#D32F2F", linewidth=2.5, alpha=0.95, zorder=10)

# Average Min Temp line (solid blue)
doy_mint_avg = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["mint"]):
        if v is not None:
            doy_mint_avg[d].append(v)
avg_mint_doys = sorted(doy_mint_avg.keys())
avg_mint_vals = [np.mean(doy_mint_avg[d]) for d in avg_mint_doys]
ax2.plot(avg_mint_doys, avg_mint_vals, color="#1565C0", linewidth=2.5, alpha=0.95, zorder=10)

# Build legend: one entry per year + labels for solid=Max / dashed=Min
import matplotlib.patches as mpatches
import matplotlib.lines as mlines

year_handles = [mpatches.Patch(color=year_colors[yr], alpha=0.7, label=str(yr)) for yr in overlay_years]
max_line = mlines.Line2D([], [], color="gray", linewidth=1.5, linestyle="-", label="Max Temp (solid)")
min_line = mlines.Line2D([], [], color="gray", linewidth=1.5, linestyle="--", label="Min Temp (dashed)")
bar_patch = mpatches.Patch(color="gray", alpha=0.5, label="Precipitation (bar)")
avg_max_handle = mlines.Line2D([], [], color="#D32F2F", linewidth=2.5, linestyle="-", label="Avg Max Temp")
avg_min_handle = mlines.Line2D([], [], color="#1565C0", linewidth=2.5, linestyle="-", label="Avg Min Temp")
avg_pcpn_handle = mlines.Line2D([], [], color="#2E7D32", linewidth=2.5, linestyle="-", label="Avg Precip")
ax1.legend(handles=[bar_patch, max_line, min_line, avg_max_handle, avg_min_handle, avg_pcpn_handle] + year_handles,
           loc="upper left", fontsize=6, ncol=8, framealpha=0.85)

ax1.set_title("All Years Overlaid — Daily Precipitation (Bar) & Max/Min Temperature (Line) on Day of Year",
              fontsize=15, fontweight="bold")
ax1.grid(True, alpha=0.2)
plt.tight_layout()

acp = os.path.join(tmpdir, "all_years_combined.png")
fig.savefig(acp, dpi=150)
plt.close(fig)

img = Image(acp)
img.width = 1400
img.height = 550
aws.add_image(img, "A3")

print("All-years-overlaid combined chart done.")

# Save Excel
output_file = "/workspaces/NOAA-table-for-Cygnus/Show_Low_Muni_AP_Climate_Data.xlsx"
wb.save(output_file)
print(f"Data saved to {output_file}")
print(f"Total data rows written: {row_num - 5}")

# Cleanup temp files
import shutil
shutil.rmtree(tmpdir, ignore_errors=True)

# --- Interactive Plotly HTML Dashboard ---
print("Generating interactive Plotly dashboard...")
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import plotly.express as px

# Every year is drawn in the same muted blue so the average and +/-2 sigma
# lines stand out; individual years read as the spread behind them.
YEAR_COLOR = "#90A4C8"
year_clrs = {yr: YEAR_COLOR for yr in overlay_years}

# Month tick positions and labels for day-of-year axis
mo_ticks = [1, 32, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335]
mo_labels = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# Precompute average per day-of-year for each feature
doy_maxt_all = defaultdict(list)
doy_mint_all = defaultdict(list)
doy_pcpn_all = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["maxt"]):
        if v is not None:
            doy_maxt_all[d].append(v)
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["mint"]):
        if v is not None:
            doy_mint_all[d].append(v)
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["pcpn"]):
        if v is not None and v != 0:
            doy_pcpn_all[d].append(v)
avg_maxt_by_doy = {d: np.mean(v) for d, v in doy_maxt_all.items()}
avg_mint_by_doy = {d: np.mean(v) for d, v in doy_mint_all.items()}
avg_pcpn_by_doy = {d: np.mean(v) for d, v in doy_pcpn_all.items()}
std_pcpn_by_doy = {d: np.std(v) for d, v in doy_pcpn_all.items()}
pcpn_2std_upper = {d: avg_pcpn_by_doy[d] + 2 * std_pcpn_by_doy[d] for d in doy_pcpn_all}
pcpn_2std_lower = {d: max(0, avg_pcpn_by_doy[d] - 2 * std_pcpn_by_doy[d]) for d in doy_pcpn_all}

# Average temperature stats per day-of-year
doy_avgt_all = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["avgt"]):
        if v is not None:
            doy_avgt_all[d].append(v)
avg_avgt_by_doy = {d: np.mean(v) for d, v in doy_avgt_all.items()}
std_avgt_by_doy = {d: np.std(v) for d, v in doy_avgt_all.items()}
avgt_2std_upper = {d: avg_avgt_by_doy[d] + 2 * std_avgt_by_doy[d] for d in doy_avgt_all}
avgt_2std_lower = {d: avg_avgt_by_doy[d] - 2 * std_avgt_by_doy[d] for d in doy_avgt_all}

# All-data precipitation stats (including zeros) for the second scatter plot
doy_pcpn_all_with_zeros = defaultdict(list)
for yr in overlay_years:
    for d, v in zip(overlay_data[yr]["doy"], overlay_data[yr]["pcpn"]):
        if v is not None:
            doy_pcpn_all_with_zeros[d].append(v)
avg_pcpn_alldata = {d: np.mean(v) for d, v in doy_pcpn_all_with_zeros.items()}
std_pcpn_alldata = {d: np.std(v) for d, v in doy_pcpn_all_with_zeros.items()}
pcpn_2std_upper_all = {d: avg_pcpn_alldata[d] + 2 * std_pcpn_alldata[d] for d in doy_pcpn_all_with_zeros}
pcpn_2std_lower_all = {d: max(0, avg_pcpn_alldata[d] - 2 * std_pcpn_alldata[d]) for d in doy_pcpn_all_with_zeros}

# Helper to build customdata with all 3 averages for hover
def build_hover_data(yr, feature_key, record_idx):
    """Returns (clean_doys, clean_vals, customdata) where customdata has [date, avg_maxt, avg_mint, avg_pcpn]."""
    clean_d, clean_v, cdata = [], [], []
    for record in result["data"]:
        rdt = datetime.strptime(record[0], "%Y-%m-%d")
        if rdt.year == yr and _to_float(record[record_idx]) is not None:
            doy = rdt.timetuple().tm_yday
            clean_d.append(doy)
            clean_v.append(_to_float(record[record_idx]))
            cdata.append([
                record[0],
                f"{avg_maxt_by_doy.get(doy, 0):.1f}",
                f"{avg_mint_by_doy.get(doy, 0):.1f}",
                f"{avg_pcpn_by_doy.get(doy, 0):.3f}"
            ])
    return clean_d, clean_v, cdata

avg_hover = (
    "<b>%{customdata[0]}</b><br>Day: %{x}<br>"
    "Avg Max Temp: %{customdata[1]}°F<br>"
    "Avg Min Temp: %{customdata[2]}°F<br>"
    "Avg Precip: %{customdata[3]} in"
    "<extra>%{fullData.name}</extra>"
)
avg_hover_noname = (
    "<b>%{customdata[0]}</b><br>Day: %{x}<br>"
    "Avg Max Temp: %{customdata[1]}°F<br>"
    "Avg Min Temp: %{customdata[2]}°F<br>"
    "Avg Precip: %{customdata[3]} in"
    "<extra></extra>"
)

# ---- Figure 1: Year Overlay - Max Temp ----
fig_maxt = go.Figure()
for yr in overlay_years:
    cd, cv, cdata = build_hover_data(yr, "maxt", 1)
    fig_maxt.add_trace(go.Scatter(
        x=cd, y=cv, mode="lines",
        name=str(yr), line=dict(color=year_clrs[yr], width=1),
        opacity=0.7, customdata=cdata,
        hovertemplate=avg_hover
    ))
avg_d = sorted(doy_maxt_all.keys())
avg_v = [avg_maxt_by_doy[d] for d in avg_d]
avg_cdata = [["", f"{avg_maxt_by_doy[d]:.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in avg_d]
fig_maxt.add_trace(go.Scatter(
    x=avg_d, y=avg_v, mode="lines", name="Average",
    line=dict(color="black", width=3), customdata=avg_cdata,
    hovertemplate="Day: %{x}<br>Avg Max Temp: %{customdata[1]}°F<br>Avg Min Temp: %{customdata[2]}°F<br>Avg Precip: %{customdata[3]} in<extra>Average</extra>"
))
fig_maxt.update_layout(
    title="Max Temperature — All Years Overlaid (Day of Year)",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    yaxis=dict(title="Temperature (°F)"),
    hovermode="closest", template="plotly_white", height=500
)

# ---- Figure 2: Year Overlay - Min Temp ----
fig_mint = go.Figure()
for yr in overlay_years:
    cd, cv, cdata = build_hover_data(yr, "mint", 2)
    fig_mint.add_trace(go.Scatter(
        x=cd, y=cv, mode="lines",
        name=str(yr), line=dict(color=year_clrs[yr], width=1),
        opacity=0.7, customdata=cdata,
        hovertemplate=avg_hover
    ))
avg_d = sorted(doy_mint_all.keys())
avg_v = [avg_mint_by_doy[d] for d in avg_d]
avg_cdata = [["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy[d]:.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in avg_d]
fig_mint.add_trace(go.Scatter(
    x=avg_d, y=avg_v, mode="lines", name="Average",
    line=dict(color="black", width=3), customdata=avg_cdata,
    hovertemplate="Day: %{x}<br>Avg Max Temp: %{customdata[1]}°F<br>Avg Min Temp: %{customdata[2]}°F<br>Avg Precip: %{customdata[3]} in<extra>Average</extra>"
))
fig_mint.update_layout(
    title="Min Temperature — All Years Overlaid (Day of Year)",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    yaxis=dict(title="Temperature (°F)"),
    hovermode="closest", template="plotly_white", height=500
)

# Reference styling for the precipitation charts: daily dots, dark mean line,
# orange +2 sigma, single "Daily Obs." legend entry, no lower band.
MEAN_COLOR = "#2C3E50"
STD2_COLOR = "#E8792B"


def daily_obs_legend_entry():
    """Legend-only marker so 26 year traces collapse to one 'Daily Obs.' entry.

    The year traces keep their own names (so hover still says which year) but are
    hidden from the legend; sharing a legendgroup makes this entry toggle them all.
    """
    return go.Scatter(
        x=[None], y=[None], mode="markers", name="Daily Obs.",
        legendgroup="daily", showlegend=True,
        marker=dict(color=YEAR_COLOR, size=6), hoverinfo="skip"
    )


# ---- Figure 3: Year Overlay - Precipitation (non-zero days) ----
fig_pcpn = go.Figure()
for yr in overlay_years:
    cd, cv, cdata = build_hover_data(yr, "pcpn", 4)
    fig_pcpn.add_trace(go.Scatter(
        x=cd, y=cv, mode="markers",
        name=str(yr), marker=dict(color=year_clrs[yr], size=4),
        legendgroup="daily", showlegend=False,
        opacity=0.6, customdata=cdata,
        hovertemplate=avg_hover
    ))
fig_pcpn.add_trace(daily_obs_legend_entry())
avg_d = sorted(doy_pcpn_all.keys())
avg_v = [avg_pcpn_by_doy[d] for d in avg_d]
avg_cdata = [["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy[d]:.3f}"] for d in avg_d]
fig_pcpn.add_trace(go.Scatter(
    x=avg_d, y=avg_v, mode="lines", name="Mean",
    line=dict(color=MEAN_COLOR, width=2), customdata=avg_cdata,
    hovertemplate="Day: %{x}<br>Avg Max Temp: %{customdata[1]}°F<br>Avg Min Temp: %{customdata[2]}°F<br>Avg Precip: %{customdata[3]} in<extra>Mean</extra>"
))
std_d = sorted(doy_pcpn_all.keys())
std_upper_v = [pcpn_2std_upper[d] for d in std_d]
std_lower_v = [pcpn_2std_lower[d] for d in std_d]  # still used by the combined chart
std_hover = "Day: %{x}<br>%{text}: %{y:.3f} in<extra></extra>"
fig_pcpn.add_trace(go.Scatter(
    x=std_d, y=std_upper_v, mode="lines", name="+2 Std Dev",
    line=dict(color=STD2_COLOR, width=2),
    text=["Avg + 2σ"] * len(std_d), hovertemplate=std_hover
))
fig_pcpn.update_layout(
    title="Precipitation (in) — Non-Zero Days: Daily Obs, Mean & +2σ",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    yaxis=dict(title="Precipitation (in)", range=[0.01, 3]),
    hovermode="closest", template="plotly_white", height=500,
    legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5)
)

# ---- Figure 3c: Precipitation Scatter - All Data (including zeros) ±2σ ----
fig_pcpn_scatter_all = go.Figure()
for yr in overlay_years:
    cd, cv, cdata = build_hover_data(yr, "pcpn", 4)
    fig_pcpn_scatter_all.add_trace(go.Scatter(
        x=cd, y=cv, mode="markers",
        name=str(yr), marker=dict(color=year_clrs[yr], size=4),
        legendgroup="daily", showlegend=False,
        opacity=0.6, customdata=cdata,
        hovertemplate=avg_hover
    ))
fig_pcpn_scatter_all.add_trace(daily_obs_legend_entry())
all_d = sorted(doy_pcpn_all_with_zeros.keys())
all_avg_v = [avg_pcpn_alldata[d] for d in all_d]
all_upper_v = [pcpn_2std_upper_all[d] for d in all_d]
all_avg_cdata = [["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_alldata[d]:.3f}"] for d in all_d]
fig_pcpn_scatter_all.add_trace(go.Scatter(
    x=all_d, y=all_avg_v, mode="lines", name="Mean",
    line=dict(color=MEAN_COLOR, width=2), customdata=all_avg_cdata,
    hovertemplate="Day: %{x}<br>Avg Precip (all data): %{customdata[3]} in<extra>Mean</extra>"
))
fig_pcpn_scatter_all.add_trace(go.Scatter(
    x=all_d, y=all_upper_v, mode="lines", name="+2 Std Dev",
    line=dict(color=STD2_COLOR, width=2),
    text=["Avg + 2σ"] * len(all_d), hovertemplate=std_hover
))
fig_pcpn_scatter_all.update_layout(
    title="Precipitation (in) — All Data: Daily Obs, Mean & +2σ",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    yaxis=dict(title="Precipitation (in)", range=[0.01, 3]),
    hovermode="closest", template="plotly_white", height=500,
    legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5)
)

# ---- Figure 5: Average Temperature Scatter - All Data ±2σ ----
fig_avgt_scatter = go.Figure()
for yr in overlay_years:
    cd, cv, cdata = build_hover_data(yr, "avgt", 3)
    fig_avgt_scatter.add_trace(go.Scatter(
        x=cd, y=cv, mode="markers",
        name=str(yr), marker=dict(color=year_clrs[yr], size=4),
        opacity=0.6, customdata=cdata,
        hovertemplate=avg_hover
    ))
avgt_d = sorted(doy_avgt_all.keys())
avgt_avg_v = [avg_avgt_by_doy[d] for d in avgt_d]
avgt_upper_v = [avgt_2std_upper[d] for d in avgt_d]
avgt_lower_v = [avgt_2std_lower[d] for d in avgt_d]
avgt_avg_cdata = [["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in avgt_d]
fig_avgt_scatter.add_trace(go.Scatter(
    x=avgt_d, y=avgt_avg_v, mode="lines", name="Average",
    line=dict(color="black", width=3), customdata=avgt_avg_cdata,
    hovertemplate="Day: %{x}<br>Avg Temp: %{y:.1f}°F<br>Avg Max Temp: %{customdata[1]}°F<br>Avg Min Temp: %{customdata[2]}°F<extra>Average</extra>"
))
avgt_std_hover = "Day: %{x}<br>%{text}: %{y:.1f}°F<extra></extra>"
fig_avgt_scatter.add_trace(go.Scatter(
    x=avgt_d, y=avgt_upper_v, mode="lines", name="+2 Std Dev",
    line=dict(color="red", width=2, dash="solid"),
    text=["Avg + 2σ"] * len(avgt_d), hovertemplate=avgt_std_hover
))
fig_avgt_scatter.add_trace(go.Scatter(
    x=avgt_d, y=avgt_lower_v, mode="lines", name="−2 Std Dev",
    line=dict(color="blue", width=2, dash="solid"),
    text=["Avg − 2σ"] * len(avgt_d), hovertemplate=avgt_std_hover
))
fig_avgt_scatter.update_layout(
    title="Average Temperature (Scatter) — All Data Avg & ±2σ (Day of Year)",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    yaxis=dict(title="Temperature (°F)"),
    hovermode="closest", template="plotly_white", height=650
)

# ---- Figure 4: Combined - Precip bars + Max/Min Temp lines ----
fig_combined = make_subplots(specs=[[{"secondary_y": True}]])
for yr in overlay_years:
    doys = overlay_data[yr]["doy"]

    # Precip bars
    cd_p, cv_p, cdata_p = build_hover_data(yr, "pcpn", 4)
    if cd_p:
        fig_combined.add_trace(go.Bar(
            x=cd_p, y=cv_p, name=f"{yr} Precip",
            marker_color=year_clrs[yr], opacity=0.35,
            customdata=cdata_p,
            hovertemplate=avg_hover_noname,
            legendgroup=str(yr), showlegend=False
        ), secondary_y=False)

    # Max temp lines
    cd_mx, cv_mx, cdata_mx = build_hover_data(yr, "maxt", 1)
    if cd_mx:
        fig_combined.add_trace(go.Scatter(
            x=cd_mx, y=cv_mx, mode="lines",
            name=str(yr), line=dict(color=year_clrs[yr], width=0.8),
            opacity=0.6, legendgroup=str(yr),
            customdata=cdata_mx,
            hovertemplate=avg_hover_noname
        ), secondary_y=True)

    # Min temp lines
    cd_mn, cv_mn, cdata_mn = build_hover_data(yr, "mint", 2)
    if cd_mn:
        fig_combined.add_trace(go.Scatter(
            x=cd_mn, y=cv_mn, mode="lines",
            name=f"{yr} Min", line=dict(color=year_clrs[yr], width=0.8, dash="dash"),
            opacity=0.6, legendgroup=str(yr), showlegend=False,
            customdata=cdata_mn,
            hovertemplate=avg_hover_noname
        ), secondary_y=True)

# Averages with all 3 values in hover
avg_all_doys = sorted(set(list(doy_maxt_all.keys()) + list(doy_mint_all.keys()) + list(doy_pcpn_all.keys())))
combined_avg_cdata = [["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in avg_all_doys]
combined_avg_hover = "Day: %{x}<br>Avg Max Temp: %{customdata[1]}°F<br>Avg Min Temp: %{customdata[2]}°F<br>Avg Precip: %{customdata[3]} in<extra></extra>"

fig_combined.add_trace(go.Scatter(
    x=sorted(doy_maxt_all.keys()),
    y=[avg_maxt_by_doy[d] for d in sorted(doy_maxt_all.keys())],
    mode="lines", name="Avg Max Temp",
    line=dict(color="#D32F2F", width=3),
    customdata=[["", f"{avg_maxt_by_doy[d]:.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in sorted(doy_maxt_all.keys())],
    hovertemplate=combined_avg_hover
), secondary_y=True)
fig_combined.add_trace(go.Scatter(
    x=sorted(doy_mint_all.keys()),
    y=[avg_mint_by_doy[d] for d in sorted(doy_mint_all.keys())],
    mode="lines", name="Avg Min Temp",
    line=dict(color="#1565C0", width=3),
    customdata=[["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy[d]:.1f}", f"{avg_pcpn_by_doy.get(d,0):.3f}"] for d in sorted(doy_mint_all.keys())],
    hovertemplate=combined_avg_hover
), secondary_y=True)
fig_combined.add_trace(go.Scatter(
    x=sorted(doy_pcpn_all.keys()),
    y=[avg_pcpn_by_doy[d] for d in sorted(doy_pcpn_all.keys())],
    mode="lines", name="Avg Precip",
    line=dict(color="#2E7D32", width=3),
    customdata=[["", f"{avg_maxt_by_doy.get(d,0):.1f}", f"{avg_mint_by_doy.get(d,0):.1f}", f"{avg_pcpn_by_doy[d]:.3f}"] for d in sorted(doy_pcpn_all.keys())],
    hovertemplate=combined_avg_hover
), secondary_y=False)
fig_combined.add_trace(go.Scatter(
    x=std_d, y=std_upper_v, mode="lines", name="Precip +2σ",
    line=dict(color="black", width=2, dash="dash"),
    text=["Avg + 2σ"] * len(std_d), hovertemplate=std_hover
), secondary_y=False)
fig_combined.add_trace(go.Scatter(
    x=std_d, y=std_lower_v, mode="lines", name="Precip −2σ",
    line=dict(color="red", width=2, dash="dash"),
    text=["Avg − 2σ"] * len(std_d), hovertemplate=std_hover
), secondary_y=False)

fig_combined.update_layout(
    title="All Years Combined — Precipitation (Bar) & Max/Min Temperature (Line)",
    xaxis=dict(title="Day of Year", tickvals=mo_ticks, ticktext=mo_labels, range=[1, 366]),
    barmode="overlay", hovermode="closest", template="plotly_white", height=600
)
fig_combined.update_yaxes(title_text="Precipitation (in)", secondary_y=False)
fig_combined.update_yaxes(title_text="Temperature (°F)", secondary_y=True)

# ---- Write combined HTML with interactive precipitation filter ----
html_path = "/workspaces/NOAA-table-for-Cygnus/Show_Low_Climate_Interactive.html"

# Get div IDs from plotly html output
combined_html = fig_combined.to_html(full_html=False, include_plotlyjs="cdn", div_id="combined-chart")
maxt_html = fig_maxt.to_html(full_html=False, include_plotlyjs=False, div_id="maxt-chart")
mint_html = fig_mint.to_html(full_html=False, include_plotlyjs=False, div_id="mint-chart")
pcpn_html = fig_pcpn.to_html(full_html=False, include_plotlyjs=False, div_id="pcpn-chart")
pcpn_scatter_all_html = fig_pcpn_scatter_all.to_html(full_html=False, include_plotlyjs=False, div_id="pcpn-scatter-all-chart")
avgt_scatter_html = fig_avgt_scatter.to_html(full_html=False, include_plotlyjs=False, div_id="avgt-scatter-chart")

download_panel = """
<div style="text-align:center; font-family:sans-serif; margin:20px 0;">
  <a href="Show_Low_Climate_Dashboard.pdf" download
     style="display:inline-block; padding:10px 26px; font-size:15px; font-weight:bold;
            background:#1565C0; color:white; text-decoration:none; border-radius:5px;">
    &#11015; Download PDF
  </a>
  <div style="color:#666; font-size:12px; margin-top:8px;">
    All six charts, one per page. Legends list the average and &plusmn;2&sigma; series;
    the individual years stay plotted but are left out of the legend.
  </div>
</div>
"""

filter_panel = """
<div style="text-align:center; font-family:sans-serif; margin:20px 0; padding:15px;
            background:#f0f4f8; border-radius:10px; max-width:700px; margin-left:auto; margin-right:auto;
            border:1px solid #ccc;">
  <h3 style="margin:0 0 10px 0; color:#2E7D32;">Precipitation Filter</h3>
  <div style="display:flex; justify-content:center; align-items:center; gap:20px; flex-wrap:wrap;">
    <div>
      <label for="precip-min" style="font-weight:bold;">Min (in):</label>
      <input type="number" id="precip-min" value="0.01" min="0" max="10" step="0.01"
             style="width:70px; padding:5px; font-size:14px; border:1px solid #999; border-radius:4px;">
    </div>
    <div>
      <label for="precip-max" style="font-weight:bold;">Max (in):</label>
      <input type="number" id="precip-max" value="3" min="0" max="10" step="0.1"
             style="width:70px; padding:5px; font-size:14px; border:1px solid #999; border-radius:4px;">
    </div>
    <button onclick="applyFilter()" style="padding:8px 20px; font-size:14px; font-weight:bold;
            background:#2E7D32; color:white; border:none; border-radius:5px; cursor:pointer;">
      Apply Filter
    </button>
    <button onclick="resetFilter()" style="padding:8px 20px; font-size:14px; font-weight:bold;
            background:#666; color:white; border:none; border-radius:5px; cursor:pointer;">
      Reset
    </button>
  </div>
</div>

<script>
function applyFilter() {
  var minVal = parseFloat(document.getElementById('precip-min').value);
  var maxVal = parseFloat(document.getElementById('precip-max').value);

  // Update Precipitation charts y-axis
  Plotly.relayout('pcpn-chart', {'yaxis.range': [minVal, maxVal]});
  Plotly.relayout('pcpn-scatter-all-chart', {'yaxis.range': [minVal, maxVal]});

  // Update Combined chart precipitation y-axis (primary y)
  Plotly.relayout('combined-chart', {'yaxis.range': [minVal, maxVal]});
}

function resetFilter() {
  document.getElementById('precip-min').value = '0';
  document.getElementById('precip-max').value = '';

  Plotly.relayout('pcpn-chart', {'yaxis.autorange': true});
  Plotly.relayout('pcpn-scatter-all-chart', {'yaxis.autorange': true});
  Plotly.relayout('combined-chart', {'yaxis.autorange': true});
}
</script>
"""

with open(html_path, "w") as f:
    f.write("<!DOCTYPE html><html><head><meta charset='utf-8'>")
    f.write("<title>Show Low Muni AP — Interactive Climate Dashboard</title></head><body>")
    f.write("<h1 style='text-align:center;font-family:sans-serif;'>Show Low Muni AP, AZ — Interactive Climate Dashboard (2001–2026)</h1>")
    f.write("<p style='text-align:center;font-family:sans-serif;color:#666;'>Hover over any point to see values. Click legend items to toggle years on/off.</p>")
    f.write(download_panel)
    f.write(filter_panel)
    f.write(combined_html)
    f.write("<hr>")
    f.write(maxt_html)
    f.write("<hr>")
    f.write(mint_html)
    f.write("<hr>")
    f.write(avgt_scatter_html)
    f.write("<hr>")
    f.write(pcpn_html)
    f.write("<hr>")
    f.write(pcpn_scatter_all_html)
    f.write("</body></html>")

print(f"Interactive dashboard saved to {html_path}")
