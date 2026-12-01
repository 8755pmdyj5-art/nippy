from python import COMP.xlsx

# -----------------------------
# Payroll Settings
# -----------------------------
TAX_RATE = 0.20          # 20%
PENSION_RATE = 0.05      # 5%
NI_RATE = 0.02           # 2%

INPUT_FILE = "COMP.xlsx"
OUTPUT_FILE = "Payroll_Output.xlsx"


def calculate_payroll(salary):
    """
    Returns payroll calculations.
    """
    tax = salary * TAX_RATE
    pension = salary * PENSION_RATE
    ni = salary * NI_RATE

    total_deductions = tax + pension + ni
    net_pay = salary - total_deductions

    return {
        "tax": tax,
        "pension": pension,
        "ni": ni,
        "deductions": total_deductions,
        "net_pay": net_pay
    }


def automate_payroll():

    workbook = load_workbook(INPUT_FILE)
    sheet = workbook.active

    # Add new headings if they don't exist
    new_columns = [
        "Tax",
        "Pension",
        "NI Deduction",
        "Total Deductions",
        "Net Pay"
    ]

    start_column = sheet.max_column + 1

    for i, heading in enumerate(new_columns):
        sheet.cell(row=1, column=start_column + i).value = heading

    # Process every employee
    for row in range(2, sheet.max_row + 1):

        salary = sheet.cell(row=row, column=4).value

        if salary is None:
            continue

        payroll = calculate_payroll(float(salary))

        sheet.cell(row=row, column=start_column).value = payroll["tax"]
        sheet.cell(row=row, column=start_column + 1).value = payroll["pension"]
        sheet.cell(row=row, column=start_column + 2).value = payroll["ni"]
        sheet.cell(row=row, column=start_column + 3).value = payroll["deductions"]
        sheet.cell(row=row, column=start_column + 4).value = payroll["net_pay"]

    workbook.save(OUTPUT_FILE)

    print("Payroll completed successfully.")
    print(f"Output saved as {OUTPUT_FILE}")


if __name__ == "__main__":
    automate_payroll()