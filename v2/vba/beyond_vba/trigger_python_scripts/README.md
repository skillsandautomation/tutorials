# Automate Excel with Python – 5 Ways to Run Your Scripts

Requires Python, xlwings and desktop Excel on Windows.

## Existing Python script – Sales.py

Place this script beside your Excel workbook containing the Orders and Summary worksheets (the Summary sheet is cleared and regenerated).

```python
import xlwings as xw

def generate_report(wb):
    orders = wb.sheets["Orders"]
    report = wb.sheets["Summary"]

    data = orders.range("A1").expand().value

    summary = {}
    for row in data[1:]:
        product = row[1]
        amount = row[2]
        if product not in summary:
            summary[product] = 0
        summary[product] += amount

    output = [["Product", "Total Sales"]]
    for product, total in summary.items():
        output.append([product, total])

    report.clear_contents()
    report.range("A1").value = output

    report.range("A1:B1").font.bold = True
    report.range(f"B2:B{len(output)}").number_format = "$#,##0.00"
    report.range("A1:B1").columns.autofit()
    wb.save()
    print("Sales report generated successfully.")

def main():
    wb = xw.Book.caller()
    generate_report(wb)

if __name__ == "__main__":
    wb = xw.Book("Sales.xlsm")
    generate_report(wb)
```

## Method 1 – Execute from the Excel ribbon

Install the xlwings Excel add-in from Command Prompt (with Excel closed).

```bat
xlwings addin install
```

Find the Python interpreter path and enter it in the xlwings ribbon’s Interpreter field.

```bat
python -c "import sys; print(sys.executable)"
```

Open Sales.xlsx and click Run main on the xlwings ribbon.

## Method 2 – Add a worksheet button

Save the workbook as Sales.xlsm, enable the xlwings VBA reference, and assign this macro to a worksheet Form Control button.

```vb
Sub GenerateSalesReport()
    RunPython "import Sales; Sales.main()"
End Sub
```

## Method 3 – Launch Python using VBA Shell

Use the built-in Shell function to launch Sales.py while Sales.xlsm is open; replace the interpreter path with your own.

```vb
Sub GenerateWithShell()
    Dim pythonExe As String
    Dim scriptPath As String
    Dim command As String

    pythonExe = "C:\Path\To\python.exe"
    scriptPath = ThisWorkbook.Path & "\Sales.py"
    command = """" & pythonExe & """ """ & scriptPath & """"

    Shell command, vbNormalFocus
End Sub
```

## Method 4 – Execute using a Windows batch file

### run_scheduled.py

Save this script beside Sales.py and Sales.xlsm to open Excel, generate the report and close the workbook.

```python
from pathlib import Path
import xlwings as xw
from Sales import generate_report


def run():
    path = Path(__file__).resolve().with_name("Sales.xlsm")

    if not path.is_file():
        raise FileNotFoundError(path)

    for app in xw.apps:
        for book in app.books:
            if book.name.lower() == path.name.lower():
                raise RuntimeError("Close Sales.xlsm before running.")

    with xw.App(visible=True, add_book=False) as app:
        wb = app.books.open(str(path), update_links=False,
                            read_only=False, notify=False)
        try:
            if wb.api.ReadOnly:
                raise RuntimeError("Sales.xlsm opened read-only.")
            generate_report(wb)
        finally:
            wb.close()


if __name__ == "__main__":
    run()
```

### run_report.bat

Replace the Python interpreter path; save and close Sales.xlsm before double-clicking the batch file to run the automation and append to run.log.

```bat
@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PYTHON=C:\Path\To\python.exe"

echo [%date% %time%] Started >> run.log
"%PYTHON%" -u run_scheduled.py >> run.log 2>&1
set "result=%ERRORLEVEL%"

if "%result%"=="0" (
    echo [%date% %time%] SUCCESS >> run.log
) else (
    echo [%date% %time%] FAILED: %result% >> run.log
)

exit /b %result%
```

## Method 5 – Windows Task Scheduler

Create a scheduled task that runs only when the user is logged on; enter the following values under Actions (adjust the folder paths).

```text
Program/script:   cmd.exe
Add arguments:    /d /c C:\ExcelPython\run_report.bat
Start in:         C:\ExcelPython
```

Under Triggers, set a daily schedule; under Settings, select Do not start a new instance if the task is already running.
