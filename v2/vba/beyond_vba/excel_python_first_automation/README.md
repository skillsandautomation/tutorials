# Your First Excel Automation with Python

Code from the Skills and Automation video.

## 1. Setup

Download Python: https://www.python.org/downloads/

Run in Command Prompt:

```cmd
python --version
python -m pip install xlwings
python -m idlelib
```

Place the supplied Excel workbook in your project folder. The code uses `Sales.xlsx`, with worksheets named `Orders` and `Summary`. Open the workbook in desktop Excel.

## 2. Hello, Python!

```python
print("Hello, Python!")
```

Save as `main.py`.

## 3. Code checkpoints

Connect to Excel and read a cell:

```python
import xlwings as xw

wb = xw.Book("Sales.xlsx")
orders = wb.sheets["Orders"]
report = wb.sheets["Summary"]

print(orders.range("A1").value)
```

Read the complete dataset:

```python
data = orders.range("A1").expand().value
print(data)
```

## 4. Complete Python script — main.py

```python
import xlwings as xw

wb = xw.Book("Sales.xlsx")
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
```

**Note:** The script clears all existing cell contents on the `Summary` worksheet. Use a dedicated report sheet and a demo copy of the workbook. If your workbook has a different filename or extension (such as `.xlsm`), update the workbook name in the code.

## 5. Run from Command Prompt

With the Excel workbook open:

```cmd
cd /d C:\ExcelPython
python main.py
```

Adjust the folder path if needed.

## 6. AI prompt from the video

```text
Write a simple standalone Python script using xlwings on Windows.
Connect to the already-open Sales.xlsx workbook. Read the contiguous
Orders table from A1 (Order ID, Product, Amount). Skip the header and
sum Amount by Product using a dictionary. Replace the contents of the
dedicated Summary sheet with Product and Total Sales starting at A1.
Bold the headers, format totals as currency, autofit columns and save.
Assume at least one valid order. No pandas, add-in or extra libraries.
Explain the code briefly for an Excel VBA developer.
```
