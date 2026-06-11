from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
import shutil, os

wb = Workbook()

OUTLETS = [
    "RTC Vastrapur", "CAFE Vijay Cross Road", "Prahladnagar",
    "South Bopal", "SHILP", "Sin Tha Bravom",
    "CG Road Chandan Complex", "Shivam Priory", "Science City",
    "Shilaj", "Factory Outlet THOL", "Maninagar",
    "Gokuldham", "Lithosphere"
]

MONTHS = [
    ("Jan", 31), ("Feb", 28), ("Mar", 31), ("Apr", 30),
    ("May", 31), ("Jun", 30), ("Jul", 31), ("Aug", 31),
    ("Sep", 30), ("Oct", 31), ("Nov", 30), ("Dec", 31)
]

EMPLOYEES = [
    ("RTC Vastrapur", "RTC1", "Manu Sada", "Kitchen", "Commi-II", 20000),
    ("RTC Vastrapur", "RTC2", "Kanu Sada", "Kitchen", "Utility Boy", 15000),
    ("CAFE Vijay Cross Road", "CAF1", "Amit Shah", "Service", "Captain", 18000),
    ("Prahladnagar", "PRA1", "Chhanu Sada", "Kitchen", "Utility Boy", 15000),
    ("Prahladnagar", "PRA2", "Ravi Patel", "Kitchen", "Commi-I", 22000),
    ("South Bopal", "SB1", "Vikas Sharma", "Kitchen", "Head Chef", 35000),
    ("South Bopal", "SB2", "Sunil Verma", "Service", "Server", 16000),
    ("SHILP", "SH1", "Dinesh Raj", "Kitchen", "Commi-II", 19000),
    ("Maninagar", "MAN1", "Prakash Joshi", "Kitchen", "Chef", 28000),
    ("Maninagar", "MAN2", "Mohan Das", "Service", "Steward", 14000),
    ("Gokuldham", "GOK1", "Rajesh Kumar", "Kitchen", "Utility Boy", 15000),
    ("CG Road Chandan Complex", "CG1", "Suresh Rao", "Service", "Manager", 40000),
    ("Science City", "SC1", "Anil Mehta", "Kitchen", "Commi-I", 23000),
    ("Factory Outlet THOL", "FOT1", "Kishan Patel", "Kitchen", "Chef", 30000),
    ("Lithosphere", "LIT1", "Deepak Singh", "Service", "Captain", 20000),
    ("Shilaj", "SHJ1", "Rohit Desai", "Kitchen", "Commi-II", 18000),
]

MONTH_HEADERS = ["S.No", "ID No", "Name", "Department", "Designation", "Gross Salary",
                  "Present Days", "Woff", "Total Days", "Extra Amount", "Days",
                  "Total Payable", "Net Payment", "Signature of Employee"]

SUMMARY_HEADERS = ["Outlet", "ID No", "Name"] + [m[0] for m in MONTHS] + ["Total"]

header_font = Font(bold=True, size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font_white = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def polish_sheet(ws):
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

# Group employees by outlet
outlet_emp_data = {}
for emp in EMPLOYEES:
    outlet_emp_data.setdefault(emp[0], []).append(emp)

# Month days ref cells (column P = 16, hidden later)
DAYS_REF_COL = 16

# --- INSTRUCTIONS ---
ws_readme = wb.create_sheet(title="Instructions", index=0)
ws_readme.sheet_properties.tabColor = "FF0000"
instructions = [
    ["EXCEL PAYROLL SYSTEM - PER-MONTH PER-OUTLET SHEETS"],
    [""],
    ["SHEET STRUCTURE:"],
    ["  Outlets              - List of all outlet names"],
    ["  Master               - All employees across all outlets"],
    ["  [Outlet] [Month]     - 12 sheets per outlet (one per month)"],
    ["  Summary              - Yearly consolidation"],
    [""],
    ["HOW TO USE:"],
    ["  1. OUTLETS: Add/remove outlet names as needed"],
    ["  2. MASTER: Add employees"],
    ["  3. Click the sheet tab for the outlet and month you want (e.g. 'RTC Vastrapur Jan')"],
    ["  4. Enter Present Days, Woff, Extra Amount, Signature for each employee"],
    ["     Total Days, Total Payable, Net Payment auto-calculate"],
    ["  5. Each month's data stays saved - switch freely between months"],
    [""],
    ["KEY FORMULAS:"],
    ["  Total Days    = Present Days + Woff"],
    ["  Days          = Fixed days for the month"],
    ["  Total Payable = (Gross / Days) * Present + Extra"],
    ["  Net Payment   = ROUND(Total Payable)"],
    [""],
]
for r_idx, row in enumerate(instructions, 1):
    for c_idx, val in enumerate(row, 1):
        cell = ws_readme.cell(row=r_idx, column=c_idx, value=val)
        if r_idx == 1:
            cell.font = Font(bold=True, size=14)
ws_readme.column_dimensions['A'].width = 100
ws_readme.sheet_view.showGridLines = False

wb.remove(wb["Sheet"])

# --- OUTLETS ---
ws_outlets = wb.create_sheet(title="Outlets")
ws_outlets.sheet_properties.tabColor = "FFC000"
ws_outlets.cell(row=1, column=1, value="Outlet Name").font = header_font_white
ws_outlets.cell(row=1, column=1).fill = header_fill
ws_outlets.cell(row=1, column=1).alignment = Alignment(horizontal="center")
ws_outlets.cell(row=1, column=1).border = thin_border
for i, outlet in enumerate(OUTLETS, 2):
    ws_outlets.cell(row=i, column=1, value=outlet).border = thin_border
outlet_table = Table(displayName="tbl_Outlets", ref=f"A1:A{1 + len(OUTLETS)}")
outlet_table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False
)
ws_outlets.add_table(outlet_table)
ws_outlets.column_dimensions['A'].width = 30
polish_sheet(ws_outlets)

# --- MASTER ---
ws_master = wb.create_sheet(title="Master")
ws_master.sheet_properties.tabColor = "4472C4"
master_headers = ["Outlet", "ID No", "Name", "Department", "Designation", "Gross Salary"]
for col, header in enumerate(master_headers, 1):
    cell = ws_master.cell(row=1, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border
for r_idx, emp in enumerate(EMPLOYEES, 2):
    for c_idx, val in enumerate(emp, 1):
        ws_master.cell(row=r_idx, column=c_idx, value=val).border = thin_border
master_ref = f"A1:F{1 + len(EMPLOYEES)}"
table = Table(displayName="tbl_Master", ref=master_ref)
table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False
)
ws_master.add_table(table)
for c, w in enumerate([26, 10, 20, 15, 18, 16], 1):
    ws_master.column_dimensions[get_column_letter(c)].width = w
dv_master_outlet = DataValidation(type="list", formula1="=OutletList", allow_blank=True)
dv_master_outlet.error = "Please select a valid Outlet"
dv_master_outlet.errorTitle = "Invalid Outlet"
ws_master.add_data_validation(dv_master_outlet)
dv_master_outlet.add("A2:A200")
polish_sheet(ws_master)

# Named ranges
defn_outlets = DefinedName("OutletList", attr_text="tbl_Outlets[Outlet Name]")
wb.defined_names.add(defn_outlets)

# --- PER-OUTLET PER-MONTH SHEETS ---
# Each sheet: 14 columns + days ref at col P
# A=S.No, B=ID No, C=Name, D=Dept, E=Design, F=Salary
# G=Present, H=Woff, I=TDays(✔), J=Extra, K=Days(✔), L=TP(✔), M=NP(✔), N=Sig
# P1=month days (hidden)

for outlet in OUTLETS:
    emps = outlet_emp_data.get(outlet, [])
    if not emps:
        continue
    for mname, mdays in MONTHS:
        safe = outlet.replace(" ", "_").replace("(","").replace(")","").replace("-","_")
        sheet_title = f"{outlet} {mname}"
        ws = wb.create_sheet(title=sheet_title[:31])
        ws.sheet_properties.tabColor = "70AD47"
        num_emps = len(emps)

        # Month days ref (col P, hidden later)
        cell_day = ws.cell(row=1, column=DAYS_REF_COL, value=mdays)
        cell_day.font = Font(size=8, color="808080")

        # Month header (row 1)
        ws['A1'] = f"Month: {mname} | Days: {mdays}"
        ws['A1'].font = Font(bold=True, size=12, color="1F4E79")

        # Table headers (row 2)
        for c, h in enumerate(MONTH_HEADERS, 1):
            cell = ws.cell(row=2, column=c, value=h)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
            cell.border = thin_border

        # Employee data
        for r_idx, emp in enumerate(emps):
            row = 3 + r_idx
            ws.cell(row=row, column=1, value=r_idx + 1).border = thin_border
            ws.cell(row=row, column=1).alignment = Alignment(horizontal="center")
            for c_idx in range(1, 6):
                val = emp[c_idx]
                cell = ws.cell(row=row, column=c_idx + 1, value=val)
                cell.border = thin_border

            # Present (manual - G)
            # Woff (manual - H)
            # TDays (auto - I)
            ws.cell(row=row, column=9).value = \
                f'=IF(OR(G{row}="",H{row}=""),"",G{row}+H{row})'
            ws.cell(row=row, column=9).border = thin_border
            # Extra (manual - J)
            # Days (auto - K) = month days ref
            day_ref = get_column_letter(DAYS_REF_COL)
            ws.cell(row=row, column=11).value = f"=${day_ref}$1"
            ws.cell(row=row, column=11).border = thin_border
            # TP (auto - L)
            ws.cell(row=row, column=12).value = \
                f'=IF(OR(F{row}="",G{row}=""),"",((F{row}/K{row})*G{row})+J{row})'
            ws.cell(row=row, column=12).border = thin_border
            # NP (auto - M)
            ws.cell(row=row, column=13).value = \
                f'=IF(L{row}="","",ROUND(L{row},0))'
            ws.cell(row=row, column=13).border = thin_border
            # Signature (manual - N)

        # Table
        last_col = 14
        last_row = 2 + num_emps
        ref = f"A2:{get_column_letter(last_col)}{last_row}"
        tbl_name = f"tbl_{safe}_{mname}"
        table = Table(displayName=tbl_name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False,
            showLastColumn=False, showRowStripes=True, showColumnStripes=False
        )
        ws.add_table(table)

        # Column widths
        widths = [6, 10, 20, 15, 18, 16, 12, 8, 10, 10, 8, 14, 14, 16]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # Hide days ref column
        ws.column_dimensions[get_column_letter(DAYS_REF_COL)].hidden = True

        # Protection
        for r_idx in range(num_emps):
            row = 3 + r_idx
            for offset in [7, 8, 10, 14]:  # G=Present, H=Woff, J=Extra, N=Sig
                ws.cell(row=row, column=offset).protection = Protection(locked=False)
        ws.protection.sheet = True
        ws.protection.select_locked_cells = True
        ws.protection.select_unlocked_cells = True
        ws.protection.auto_filter = True
        ws.protection.sort = True

        polish_sheet(ws)

    # After all months for this outlet, move them to be adjacent
    # (they'll be in creation order, which groups them by outlet)

# --- SUMMARY ---
ws_summary = wb.create_sheet(title="Summary")
ws_summary.sheet_properties.tabColor = "FFC000"
for col, header in enumerate(SUMMARY_HEADERS, 1):
    cell = ws_summary.cell(row=1, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# Tab color legend per outlet for easy spotting
outlet_colors = {}
for outlet in OUTLETS:
    safe = outlet.replace(" ", "_").replace("(","").replace(")","").replace("-","_")
    outlet_colors[outlet] = safe

summary_employees = [e for e in EMPLOYEES]
for r_idx, emp in enumerate(summary_employees, 2):
    ws_summary.cell(row=r_idx, column=1, value=emp[0]).border = thin_border
    ws_summary.cell(row=r_idx, column=2, value=emp[1]).border = thin_border
    ws_summary.cell(row=r_idx, column=3, value=emp[2]).border = thin_border
    safe = emp[0].replace(" ", "_").replace("(","").replace(")","").replace("-","_")
    for m_idx, (mname, _) in enumerate(MONTHS):
        tbl_ref = f"tbl_{safe}_{mname}"
        col_letter = get_column_letter(4 + m_idx)
        ws_summary.cell(row=r_idx, column=4 + m_idx).value = \
            f'=IFERROR(INDEX({tbl_ref}[Net Payment],MATCH($B{r_idx},{tbl_ref}[ID No],0)),"")'
        ws_summary.cell(row=r_idx, column=4 + m_idx).border = thin_border
    total_col = 4 + len(MONTHS)
    last_month_col = get_column_letter(3 + len(MONTHS))
    ws_summary.cell(row=r_idx, column=total_col).value = \
        f'=IF(SUM(D{r_idx}:{last_month_col}{r_idx})=0,"",SUM(D{r_idx}:{last_month_col}{r_idx}))'
    ws_summary.cell(row=r_idx, column=total_col).border = thin_border

summary_ref = f"A1:{get_column_letter(len(SUMMARY_HEADERS))}{1 + len(summary_employees)}"
table = Table(displayName="tbl_Summary", ref=summary_ref)
table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False
)
ws_summary.add_table(table)
summary_widths = [26, 10, 20] + [8] * 12 + [12]
for i, w in enumerate(summary_widths, 1):
    ws_summary.column_dimensions[get_column_letter(i)].width = w
polish_sheet(ws_summary)

wb.move_sheet("Summary", offset=len(wb.sheetnames) - 1)

out_path = "C:\\Users\\Janak\\AppData\\Local\\Temp\\opencode\\payroll.xlsx"
wb.save(out_path)
print(f"payroll.xlsx generated at {out_path}")
for dest in ["C:\\Users\\Janak\\payroll.xlsx", "D:\\payroll.xlsx"]:
    try:
        shutil.copy2(out_path, dest)
        print(f"Copied to {dest}")
    except:
        try:
            os.remove(dest)
            shutil.copy2(out_path, dest)
            print(f"Copied to {dest}")
        except:
            print(f"Could not copy to {dest} (file may be open)")
print("payroll.xlsx generated successfully!")
