import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

# --- Sample data ---
data = {
    "Month": ["Jan","Feb","Mar","Apr","May","Jun"],
    "Revenue": [4200, 5100, 3800, 6200, 7100, 8400],
    "Clients": [3, 4, 3, 5, 6, 7],
    "Hours": [62, 74, 55, 88, 95, 110]
}
df = pd.DataFrame(data)
df.to_csv("sample_data.csv", index=False)
print("✓ sample_data.csv created")

# --- Generate charts ---
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 4))
fig.patch.set_facecolor('#1a1a2e')

ax1.bar(df["Month"], df["Revenue"], color="#4A90D9")
ax1.set_title("Monthly Revenue ($)", color="white", fontsize=13, pad=10)
ax1.set_ylabel("USD", color="white")
ax1.tick_params(colors="white")
ax1.set_facecolor('#16213e')
for spine in ax1.spines.values(): spine.set_edgecolor('#333')

ax2.plot(df["Month"], df["Clients"], marker="o", color="#E67E22", linewidth=2.5)
ax2.fill_between(df["Month"], df["Clients"], alpha=0.2, color="#E67E22")
ax2.set_title("Clients Per Month", color="white", fontsize=13, pad=10)
ax2.set_ylabel("# Clients", color="white")
ax2.tick_params(colors="white")
ax2.set_facecolor('#16213e')
for spine in ax2.spines.values(): spine.set_edgecolor('#333')

plt.tight_layout(pad=2)
plt.savefig("charts.png", dpi=150, bbox_inches='tight')
plt.close()
print("✓ charts.png saved")

# --- Write Excel file ---
output_file = "freelance_report.xlsx"
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Data", index=False)
    pd.DataFrame().to_excel(writer, sheet_name="Report", index=False)
    pd.DataFrame().to_excel(writer, sheet_name="Summary", index=False)

wb = load_workbook(output_file)

# ── Data sheet styling ──────────────────────────────────────────────────────
ws_data = wb["Data"]
header_fill = PatternFill("solid", fgColor="1F3864")
header_font = Font(bold=True, color="FFFFFF", size=11)
border = Border(
    bottom=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC')
)
for cell in ws_data[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center')
for row in ws_data.iter_rows(min_row=2):
    for i, cell in enumerate(row):
        cell.alignment = Alignment(horizontal='center')
        if i == 1:  # Revenue column
            cell.number_format = '"$"#,##0'
        cell.border = border
for col in ws_data.columns:
    ws_data.column_dimensions[get_column_letter(col[0].column)].width = 14
ws_data.freeze_panes = "A2"

# ── Report sheet ────────────────────────────────────────────────────────────
ws_rep = wb["Report"]
ws_rep["A1"] = "Freelance Performance Report — Jan–Jun 2025"
ws_rep["A1"].font = Font(bold=True, size=16, color="1F3864")
ws_rep["A2"] = "Auto-generated from sales data CSV"
ws_rep["A2"].font = Font(size=10, color="888888", italic=True)
ws_rep["A3"] = ""
img = XLImage("charts.png")
img.width  = 700
img.height = 240
img.anchor = "A4"
ws_rep.add_image(img)
ws_rep.column_dimensions["A"].width = 20

# ── Summary sheet ────────────────────────────────────────────────────────────
ws_sum = wb["Summary"]
ws_sum["A1"] = "KPI Summary"
ws_sum["A1"].font = Font(bold=True, size=14, color="FFFFFF")
ws_sum["A1"].fill = PatternFill("solid", fgColor="1F3864")

kpis = [
    ("Total Revenue",   f"${df['Revenue'].sum():,}"),
    ("Average Monthly", f"${df['Revenue'].mean():,.0f}"),
    ("Best Month",      f"{df.loc[df['Revenue'].idxmax(),'Month']} (${df['Revenue'].max():,})"),
    ("Total Clients",   str(df['Clients'].sum())),
    ("Total Hours",     str(df['Hours'].sum())),
    ("Avg $/Hour",      f"${df['Revenue'].sum()/df['Hours'].sum():.2f}"),
]
fill_a = PatternFill("solid", fgColor="EBF3FB")
fill_b = PatternFill("solid", fgColor="FFFFFF")
for i, (label, value) in enumerate(kpis, start=2):
    ws_sum[f"A{i}"] = label
    ws_sum[f"B{i}"] = value
    fill = fill_a if i % 2 == 0 else fill_b
    ws_sum[f"A{i}"].fill = fill
    ws_sum[f"B{i}"].fill = fill
    ws_sum[f"A{i}"].font = Font(bold=True, size=11)
    ws_sum[f"B{i}"].font = Font(size=11, color="1F3864")
    ws_sum[f"A{i}"].alignment = Alignment(horizontal='left', indent=1)
    ws_sum[f"B{i}"].alignment = Alignment(horizontal='right', indent=1)
ws_sum.column_dimensions["A"].width = 22
ws_sum.column_dimensions["B"].width = 22

wb.save(output_file)
print(f"✓ {output_file} created with 3 sheets: Data, Report, Summary")
print()
print("=== KPI SUMMARY ===")
for label, value in kpis:
    print(f"  {label:<20} {value}")
print()
print("All done! Open freelance_report.xlsx to see your portfolio piece.")
