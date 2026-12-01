"""Calculate tax, pension, NI, deductions, and net pay from COMP.xlsx.

Run from this folder with:
    python3 payroll_automation.py

Install the Excel package first if needed:
    python3 -m pip install openpyxl

This script reads COMP.xlsx and creates Payroll_Output.xlsx. Its payment status
and reference are simulated for lesson purposes; it does not send money.
"""

from datetime import datetime
from pathlib import Path
import random
from openpyxl import load_workbook


# These are the rates from the example code. They are assumptions, not values
# taken from COMP.xlsx. Change them to the rates approved for your payroll.
TAX_RATE = 0.20
PENSION_RATE = 0.05
NI_RATE = 0.02

# COMP.xlsx is in your home folder. Keep the output beside this script.
SCRIPT_FOLDER = Path(__file__).resolve().parent
INPUT_FILE = Path("/Users/kwameyoung/COMP.xlsx")
OUTPUT_FILE = SCRIPT_FOLDER / "Payroll_Output.xlsx"


def calculate_payroll(salary):
    """Return deductions and net pay for one salary."""
    tax = round(salary * TAX_RATE, 2)
    pension = round(salary * PENSION_RATE, 2)
    ni_deduction = round(salary * NI_RATE, 2)

    total_deductions = round(tax + pension + ni_deduction, 2)
    net_pay = round(salary - total_deductions, 2)

    return tax, pension, ni_deduction, total_deductions, net_pay


def automate_payroll():
    """Read employees, calculate payroll, and save a new workbook."""
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Could not find the input workbook: {INPUT_FILE}")

    workbook = load_workbook(INPUT_FILE)
    sheet = workbook.active

    # Find the salary column by its heading instead of assuming column D.
    headings = {}
    for column in range(1, sheet.max_column + 1):
        heading = sheet.cell(row=1, column=column).value
        if heading is not None:
            headings[str(heading).strip().upper()] = column

    if "SALARY" not in headings:
        raise ValueError("The workbook must have a SALARY heading in row 1.")

    salary_column = headings["SALARY"]

    # The source workbook already has NET PAY and TOTAL columns. Keep those
    # values unchanged and use a distinct heading for this new calculation.
    new_headings = [
        "Tax",
        "Pension",
        "NI Deduction",
        "Calculated Total Deductions",
        "Calculated Net Pay",
        "Payment Status",
        "Payment Date",
        "Payment Reference",
    ]

    # Reuse these columns if the script is run again, avoiding duplicate fields.
    output_columns = {}
    for heading in new_headings:
        normalized = heading.upper()
        if normalized in headings:
            output_columns[heading] = headings[normalized]
        else:
            next_column = sheet.max_column + 1
            sheet.cell(row=1, column=next_column).value = heading
            headings[normalized] = next_column
            output_columns[heading] = next_column

    # Calculate payroll for each row that has a salary.
    employee_rows = []
    for row_number in range(2, sheet.max_row + 1):
        salary_value = sheet.cell(row=row_number, column=salary_column).value
        if salary_value in (None, ""):
            continue

        try:
            salary = float(salary_value)
        except (TypeError, ValueError):
            raise ValueError(f"Salary in row {row_number} is not a number: {salary_value!r}")

        if salary < 0:
            raise ValueError(f"Salary in row {row_number} cannot be negative.")

        tax, pension, ni_deduction, total_deductions, net_pay = calculate_payroll(salary)
        values = [tax, pension, ni_deduction, total_deductions, net_pay]

        for heading, value in zip(new_headings[:5], values):
            cell = sheet.cell(row=row_number, column=output_columns[heading])
            cell.value = value
            cell.number_format = '£#,##0.00;[Red](£#,##0.00)'

        employee_id_column = headings.get("EMPLOYEE ID")
        employee_id = sheet.cell(row=row_number, column=employee_id_column).value if employee_id_column else f"row {row_number}"
        employee_rows.append((row_number, str(employee_id), net_pay))

    # Lesson-only simulation: create a fake transfer reference for each row.
    for row_number, employee_id, net_pay in employee_rows:
        reference = f"SIM-{random.randint(1000000000, 9999999999)}"
        sheet.cell(row=row_number, column=output_columns["Payment Status"]).value = f"Salary sent to employee ID {employee_id} (simulated)"
        sheet.cell(row=row_number, column=output_columns["Payment Date"]).value = datetime.now().strftime("%Y-%m-%d %H:%M")
        sheet.cell(row=row_number, column=output_columns["Payment Reference"]).value = reference

    # Save a separate copy so the original COMP.xlsx remains unchanged.
    workbook.save(OUTPUT_FILE)
    print("Payroll calculations completed.")
    print(f"Output saved as: {OUTPUT_FILE.resolve()}")
    print("The original NET PAY and TOTAL columns were left unchanged.")
    print("Salary status marked as sent (simulated); no money was transferred.")


if __name__ == "__main__":
    try:
        automate_payroll()
    except (FileNotFoundError, PermissionError, ValueError) as error:
        print(f"Payroll stopped: {error}")
