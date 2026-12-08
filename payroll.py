"""Calculate example payroll amounts from COMP.xlsx.

Run this file with: python3 payroll.py
The script uses packages installed in the local .venv314 folder.

Payment records are simulations only. This script does not send money.
"""

from datetime import datetime
import math
from pathlib import Path
import random
import sys

# Let the uv-managed Python command reuse packages from this script's .venv.
SCRIPT_FOLDER = Path(__file__).resolve().parent
venv_library = SCRIPT_FOLDER / ".venv314" / "lib"
for local_packages in venv_library.glob("python*/site-packages"):
    sys.path.insert(0, str(local_packages))

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle


# Example rates from the supplied code. Confirm these before real payroll use.
TAX_RATE = 0.20
PENSION_RATE = 0.05
NI_RATE = 0.02

SCRIPT_FOLDER = Path(__file__).resolve().parent
INPUT_FILE = Path("/Users/kwameyoung/COMP.xlsx")
OUTPUT_FILE = SCRIPT_FOLDER / "Payroll_Output.xlsx"
PAYSLIP_FOLDER = SCRIPT_FOLDER / "Payslips"


def calculate_payroll(salary):
    """Calculate deductions and net pay for one employee."""
    tax = round(salary * TAX_RATE, 2)
    pension = round(salary * PENSION_RATE, 2)
    ni_deduction = round(salary * NI_RATE, 2)
    total_deductions = round(tax + pension + ni_deduction, 2)
    net_pay = round(salary - total_deductions, 2)
    return tax, pension, ni_deduction, total_deductions, net_pay


def create_payslip(employee, run_time):
    """Create one PDF payslip for an employee."""
    PAYSLIP_FOLDER.mkdir(exist_ok=True)
    safe_id = "".join(char if char.isalnum() or char in "-_" else "_" for char in employee["employee_id"])
    if not safe_id:
        safe_id = "employee"
    pdf_path = PAYSLIP_FOLDER / f"Payslip_{safe_id}.pdf"

    document = SimpleDocTemplate(
        str(pdf_path), pagesize=A4,
        rightMargin=48, leftMargin=48, topMargin=48, bottomMargin=48,
    )
    styles = getSampleStyleSheet()
    content = [
        Paragraph("Employee Payslip", styles["Title"]),
        Spacer(1, 12),
    ]

    employee_info = [
        ["Employee ID", employee["employee_id"]],
        ["NI", employee.get("ni", "")],
        ["Pay date", run_time],
    ]
    info_table = Table(employee_info, colWidths=[120, 350])
    info_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF0F6")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C7D0D9")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 8),
    ]))
    content.extend([info_table, Spacer(1, 18)])

    pay_items = [
        ["Pay item", "Amount"],
        ["Gross salary", f"£{employee['salary']:,.2f}"],
        ["Tax", f"-£{employee['tax']:,.2f}"],
        ["Pension", f"-£{employee['pension']:,.2f}"],
        ["NI deduction", f"-£{employee['ni_deduction']:,.2f}"],
        ["Total deductions", f"-£{employee['deductions']:,.2f}"],
        ["Net pay", f"£{employee['net_pay']:,.2f}"],
    ]
    pay_table = Table(pay_items, colWidths=[350, 120])
    pay_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#244062")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("ALIGN", (1, 1), (1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C7D0D9")),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#EAF0F6")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("PADDING", (0, 0), (-1, -1), 8),
    ]))
    content.extend([pay_table, Spacer(1, 18)])

    payment_info = [
        ["Payment status", employee["payment_status"]],
        ["Payment reference", employee["payment_reference"]],
    ]
    payment_table = Table(payment_info, colWidths=[120, 350])
    payment_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF0F6")),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C7D0D9")),
        ("PADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    content.extend([
        payment_table,
        Spacer(1, 12),
        Paragraph("Payment information is simulated. No money was transferred.", styles["Normal"]),
    ])
    document.build(content)
    return pdf_path


def automate_payroll():
    """Read the employee workbook, calculate pay, and save a separate copy."""
    if not INPUT_FILE.is_file():
        raise FileNotFoundError(f"Could not find the input workbook: {INPUT_FILE}")

    workbook = load_workbook(INPUT_FILE)
    sheet = workbook.active

    # Map each heading to its column so the script does not depend on column order.
    headings = {}
    for column in range(1, sheet.max_column + 1):
        heading = sheet.cell(row=1, column=column).value
        if heading is not None:
            headings[str(heading).strip().upper()] = column

    for required in ("EMPLOYEE ID", "SALARY"):
        if required not in headings:
            raise ValueError(f"The workbook must have an {required} heading in row 1.")

    employee_id_column = headings["EMPLOYEE ID"]
    salary_column = headings["SALARY"]
    source_total_column = headings.get("TOTAL")

    new_headings = [
        "Tax", "Pension", "NI Deduction", "Calculated Total Deductions",
        "Calculated Net Pay", "Payment Status", "Payment Date", "Payment Reference",
    ]

    # Reuse existing output columns so repeated runs do not add duplicate headings.
    output_columns = {}
    for heading in new_headings:
        normalized = heading.upper()
        if normalized in headings:
            output_columns[heading] = headings[normalized]
        else:
            column = sheet.max_column + 1
            sheet.cell(row=1, column=column).value = heading
            headings[normalized] = column
            output_columns[heading] = column

    employee_rows = []
    seen_ids = set()

    for row_number in range(2, sheet.max_row + 1):
        employee_id_value = sheet.cell(row=row_number, column=employee_id_column).value
        salary_value = sheet.cell(row=row_number, column=salary_column).value

        # Ignore completely blank rows, but reject an employee row without salary.
        if employee_id_value in (None, "") and salary_value in (None, ""):
            continue
        if employee_id_value in (None, ""):
            raise ValueError(f"Employee ID is missing in row {row_number}.")
        if salary_value in (None, ""):
            raise ValueError(f"Salary is missing for employee in row {row_number}.")

        employee_id = str(employee_id_value).strip()
        if not employee_id:
            raise ValueError(f"Employee ID is blank in row {row_number}.")
        if employee_id.casefold() in seen_ids:
            raise ValueError(f"Duplicate employee ID {employee_id!r} in row {row_number}.")
        seen_ids.add(employee_id.casefold())

        try:
            salary = float(salary_value)
        except (TypeError, ValueError):
            raise ValueError(f"Salary in row {row_number} is not a number: {salary_value!r}")
        if not math.isfinite(salary) or salary < 0:
            raise ValueError(f"Salary in row {row_number} must be a finite, nonnegative number.")

        tax, pension, ni_deduction, deductions, net_pay = calculate_payroll(salary)
        calculated = [tax, pension, ni_deduction, deductions, net_pay]
        for heading, value in zip(new_headings[:5], calculated):
            cell = sheet.cell(row=row_number, column=output_columns[heading])
            cell.value = value
            cell.number_format = '£#,##0.00;[Red](£#,##0.00)'

        source_total = None
        if source_total_column:
            value = sheet.cell(row=row_number, column=source_total_column).value
            if value not in (None, ""):
                try:
                    source_total = float(value)
                except (TypeError, ValueError):
                    raise ValueError(f"TOTAL in row {row_number} is not a number: {value!r}")
                if not math.isfinite(source_total):
                    raise ValueError(f"TOTAL in row {row_number} must be a finite number.")

        employee_rows.append({
            "row": row_number,
            "employee_id": employee_id,
            "salary": salary,
            "tax": tax,
            "pension": pension,
            "deductions": deductions,
            "net_pay": net_pay,
            "source_total": source_total,
            "ni_number": str(sheet.cell(row=row_number, column=headings["NI"]).value or "") if "NI" in headings else "",
            "ni_deduction": ni_deduction,
        })

    if not employee_rows:
        raise ValueError("No employee rows with salary were found.")

    # Add clearly marked, fake references for demonstration only.
    used_references = set()
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    for employee in employee_rows:
        reference = f"SIM-{random.randint(1000000000, 9999999999)}"
        while reference in used_references:
            reference = f"SIM-{random.randint(1000000000, 9999999999)}"
        used_references.add(reference)

        row = employee["row"]
        employee_id = employee["employee_id"]
        employee["payment_status"] = f"Salary sent to employee ID {employee_id} (simulated)"
        employee["payment_date"] = run_time
        employee["payment_reference"] = reference
        employee["ni"] = employee["ni_number"]
        sheet.cell(row=row, column=output_columns["Payment Status"]).value = employee["payment_status"]
        sheet.cell(row=row, column=output_columns["Payment Date"]).value = run_time
        sheet.cell(row=row, column=output_columns["Payment Reference"]).value = reference

    # Create a separate payslip PDF for each employee ID.
    payslip_files = [create_payslip(employee, run_time) for employee in employee_rows]

    # Summary totals add the rounded employee-level amounts shown on the payroll sheet.
    if "Payroll Summary" in workbook.sheetnames:
        del workbook["Payroll Summary"]
    summary = workbook.create_sheet("Payroll Summary")
    summary.append(["Payroll Summary", "Value"])
    summary_data = [
        ("Generated at", run_time),
        ("Employees processed", len(employee_rows)),
        ("Total salary", round(sum(e["salary"] for e in employee_rows), 2)),
        ("Tax total", round(sum(e["tax"] for e in employee_rows), 2)),
        ("Pension total", round(sum(e["pension"] for e in employee_rows), 2)),
        ("NI deduction total", round(sum(e["ni_deduction"] for e in employee_rows), 2)),
        ("Total deductions", round(sum(e["deductions"] for e in employee_rows), 2)),
        ("Calculated net payroll", round(sum(e["net_pay"] for e in employee_rows), 2)),
        ("Tax rate assumption", f"{TAX_RATE:.0%}"),
        ("Pension rate assumption", f"{PENSION_RATE:.0%}"),
        ("NI rate assumption", f"{NI_RATE:.0%}"),
        ("Payment status", "Simulated only; no money was transferred"),
    ]
    for item in summary_data:
        summary.append(list(item))

    source_values = [e["source_total"] for e in employee_rows if e["source_total"] is not None]
    if source_values:
        calculated_net = sum(e["net_pay"] for e in employee_rows)
        source_net = sum(source_values)
        mismatches = sum(
            e["source_total"] is not None and round(e["net_pay"] - e["source_total"], 2) != 0
            for e in employee_rows
        )
        summary.append(["Source TOTAL", round(source_net, 2)])
        summary.append(["Calculated net less source TOTAL", round(calculated_net - source_net, 2)])
        summary.append(["Employees with different net pay", mismatches])
        summary.append([
            "Review note",
            "The 20% + 5% + 2% rates are example assumptions and differ from the source TOTAL values.",
        ])

    for cell in summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
    summary.column_dimensions["A"].width = 42
    summary.column_dimensions["B"].width = 85
    for row in summary.iter_rows(min_row=2, min_col=2, max_col=2):
        label = summary.cell(row=row[0].row, column=1).value
        if isinstance(row[0].value, (int, float)) and label != "Employees processed":
            row[0].number_format = '£#,##0.00;[Red](£#,##0.00)'

    # Save as a new file. If Excel has the output open, close it and run again.
    workbook.save(OUTPUT_FILE)
    print("Payroll calculations completed.")
    print(f"Output saved as: {OUTPUT_FILE}")
    print(f"Created {len(payslip_files)} payslip PDF(s) in: {PAYSLIP_FOLDER}")
    print("The original NET PAY and TOTAL columns were left unchanged.")
    print("Payment statuses and references are simulated; no money was transferred.")


if __name__ == "__main__":
    try:
        automate_payroll()
    except (FileNotFoundError, PermissionError, OSError, ValueError) as error:
        print(f"Payroll stopped: {error}")
