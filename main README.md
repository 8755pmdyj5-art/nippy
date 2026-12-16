# Nippy Payroll Automation

A beginner-friendly Python project that reads employee salary data from an Excel workbook, calculates example payroll deductions, and saves the results to a separate workbook.

> **Important:** This project calculates payroll figures for learning and demonstration. It does not approve payroll or send money to employees. The tax, pension, and NI rates below are example assumptions and must be checked before any real payroll use.

## What it does

The main script, `payroll1.py`:

- Reads employee information from `COMP.xlsx`.
- Finds the salary column using the `SALARY` heading in the first row.
- Calculates tax, pension, National Insurance (NI), total deductions, and net pay.
- Skips rows with a blank salary and stops with a clear error for a missing salary heading, a nonnumeric salary, or a negative salary.
- Saves the calculated values in `Payroll_Output.xlsx`, leaving the original workbook unchanged.
- Reuses its output columns if run again, rather than adding duplicate headings.

The example calculation rates in `payroll1.py` are:

| Calculation | Example rate |
| --- | ---: |
| Tax | 20% |
| Pension | 5% |
| NI | 2% |

These are assumptions in the code, not rates read from `COMP.xlsx`.

## Requirements

- macOS, Windows, or Linux
- Python 3
- An Excel workbook named `COMP.xlsx`
- Python packages `openpyxl` and `pytest`

## Setup on macOS

Open the project folder in VS Code, then open **Terminal → New Terminal**. Run:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install openpyxl pytest
```

If `.venv` already exists, activate it and install the packages:

```bash
source .venv/bin/activate
python -m pip install openpyxl pytest
```

## Prepare the input workbook

Place `COMP.xlsx` in the location specified by `INPUT_FILE` near the top of `payroll1.py`. By default, the script currently looks for:

```text
/Users/kwameyoung/COMP.xlsx
```

Change that path in `payroll1.py` if your workbook is stored elsewhere. The first row of the workbook must contain a column heading named `SALARY`. Employee salary values should be numbers and should not be negative. Blank salary cells are skipped.

## Run the payroll calculation

With the virtual environment activated, run:

```bash
python payroll1.py
```

The script writes `Payroll_Output.xlsx` into the project folder and prints its location. The input workbook is not overwritten.

## Run the tests

The tests use temporary sample workbooks, so they do not need to process your actual employee workbook. Run them from the project folder:

```bash
python -m pytest -p no:cacheprovider test_payroll.py
```

The test suite checks salary calculations and rounding, input validation, blank salaries, output workbook creation, preservation of existing values, and avoiding duplicate output headings.

## Project files

- `payroll1.py` — payroll calculation and Excel workbook automation.
- `test_payroll.py` — pytest tests for the functions in `payroll1.py`.
- `COMP.xlsx` — input workbook; keep this file private and do not commit sensitive employee data to a public repository.
- `Payroll_Output.xlsx` — generated output workbook.
- `Payslips/` — folder for payslip-related project files, if used.

## Limitations

The current script only calculates and stores payroll figures in an Excel file. It does not include payroll officer or finance approval, create one payslip per employee, verify legal tax rules, or make bank payments. Review all rates and results with an authorized payroll professional before relying on them.
