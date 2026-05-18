# ============================================================
# CTS Group Inspections Excel Template Generator (v7 - Final)
# Author: Florian Demir (Sustainability Data Analyst)
# ============================================================

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment, Protection
from datetime import datetime
from pathlib import Path
import shutil

# === SETTINGS ===
output_dir = Path(r"C:\Users\FlorianDemir\Desktop\Desktop_October\Health and Safety Dashboard\Excel File Creation\Outputs-Inspection")
output_dir.mkdir(parents=True, exist_ok=True)

sites = ["BIMMS", "DEN01", "FIN04", "Kvandal", "Pegasus", "Vantaa", "Conapto", "CTS"]

# === HEADER STYLE ===
header_fill = PatternFill(start_color="00B0F0", end_color="00B0F0", fill_type="solid")  # Blue
header_font = Font(bold=True, color="FFFFFF")  # White text
header_border = Border(
    left=Side(border_style="thin", color="000000"),
    right=Side(border_style="thin", color="000000"),
    top=Side(border_style="thin", color="000000"),
    bottom=Side(border_style="thin", color="000000"),
)
center_align = Alignment(horizontal="center", vertical="center")

# === HEADER TEMPLATE ===
base_headers = [
    "Site",
    "Week",
    "Date",
    "{Site} Inspections Planned",
    "{Site} Inspections Completed",
    "{Site} Findings",
    "{Site} Actions",
    "{Site} Closed",
    "{Site} Open"
]

# === FUNCTIONS ===
def style_headers(ws):
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border
        cell.alignment = center_align

def protect_headers(ws):
    ws.protection.sheet = True
    ws.protection.enable()
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.protection = Protection(locked=False)

# === GENERATE FILES ===
for site in sites:
    wb = Workbook()
    ws = wb.active
    ws.title = "Inspections"

    # Replace {Site} with site name in headers
    headers = [h.replace("{Site}", site) for h in base_headers]
    ws.append(headers)
    style_headers(ws)

    # 52 rows (W1–W52)
    for week in range(1, 53):
        ws.append([f"W{week}", "", "", "", "", "", "", ""])

    # Date column format (DD/MM/YYYY)
    for cell in ws["B"][1:]:
        cell.number_format = "DD/MM/YYYY"

    # Auto column width
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 3

    # Protect header row only
    protect_headers(ws)

    # Save file
    file_path = output_dir / f"{site}_Inspections.xlsx"
    wb.save(file_path)

# === README FILE ===
readme_text = f"""README - CTS Group Inspections Reporting Templates (v7)

Each site has a separate Inspections Excel template:

Headers:
Week# | Date | [Site] Inspections Planned | [Site] Inspections Completed | [Site] Findings |
[Site] Actions | [Site] Closed | [Site] Open

Instructions:
- Enter the total number of inspections planned, completed, findings, actions, closed and open for each week.
- Use numeric values only in numeric fields.
- Enter date in format DD/MM/YYYY (e.g. 02/06/2025).
- Each file includes 52 weeks (W1–W52) prefilled in the “Week#” column.
- Do NOT rename columns or sheets.
- Update your site’s own file on SharePoint weekly.
- Python Script automatically merges all site inspection data into Power BI.

Created by: Florian Demir
Date: {datetime.now().strftime("%d/%m/%Y")}
If you encounter any issues or delays, please email: florian.d@cts-nordics.com
"""
readme_path = output_dir / "README.txt"
with open(readme_path, "w", encoding="utf-8") as f:
    f.write(readme_text)

# === ZIP EVERYTHING ===
zip_path = output_dir.with_suffix(".zip")
shutil.make_archive(str(zip_path).replace(".zip", ""), 'zip', output_dir)

print(f"✅ All inspection templates created successfully in: {output_dir}")
print(f"📦 ZIP file created at: {zip_path}")
