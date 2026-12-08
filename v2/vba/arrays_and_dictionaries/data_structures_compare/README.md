# Excel VBA: Arrays vs Collections vs Dictionaries – When to Use Each

Code and sample data from the **Skills and Automation** Excel VBA tutorial. The examples below follow the order of the video, using one sales dataset to explore different data structures.

## 1. Sample Excel data

Create a worksheet named `Sales` and enter the following data in cells `A1:C8`.

| Order ID | Product | Amount |
|---:|---|---:|
| 1001 | Laptop | 1200 |
| 1002 | Monitor | 350 |
| 1003 | Laptop | 1400 |
| 1004 | Keyboard | 80 |
| 1005 | Monitor | 400 |
| 1006 | Laptop | 1100 |
| 1007 | Monitor | 450 |

Save the workbook as `VBADataStructures.xlsm`. In the VBA editor, create a standard module named `modDataStructures` and open the Immediate Window (`Ctrl+G`).

## 2. Arrays – Reading Excel data into memory

### Read the Excel range into a two-dimensional array

```vb
Option Explicit

Sub ProcessSales()
    Dim sales As Variant

    sales = ThisWorkbook.Worksheets("Sales").Range("A2:C8").Value2

    Debug.Print sales(1, 2)
End Sub
```

Output:

```text
Laptop
```

### Loop through the array

Replace the `Debug.Print` example with the following loop. Keep the `sales` declaration and range assignment.

```vb
Dim i As Long

For i = 1 To UBound(sales, 1)
    Debug.Print sales(i, 2), sales(i, 3)
Next i
```

Output:

```text
Laptop          1200
Monitor         350
Laptop          1400
Keyboard        80
Monitor         400
Laptop          1100
Monitor         450
```

## 3. Dynamic arrays – Building a list of qualifying products

**Requirement:** Extract product names for orders worth $300 or more. Retain duplicates and leave the original data unchanged.

Remove or comment out the previous `Debug.Print` examples and replace the procedure with the following version.

```vb
Sub ProcessSales()
    Dim sales As Variant
    Dim i As Long

    sales = ThisWorkbook.Worksheets("Sales").Range("A2:C8").Value2

    Dim products() As String
    Dim productCount As Long

    For i = 1 To UBound(sales, 1)
        If sales(i, 3) >= 300 Then
            productCount = productCount + 1
            ReDim Preserve products(1 To productCount)
            products(productCount) = sales(i, 2)
        End If
    Next i

    For i = 1 To productCount
        Debug.Print products(i)
    Next i
End Sub
```

Output:

```text
Laptop
Monitor
Laptop
Monitor
Laptop
Monitor
```

## 4. Collections – Building a growing list

Implement the same requirement using a Collection. Add the following code inside `ProcessSales`, after the dynamic array implementation and before `End Sub`. It reuses the original `sales` array and `i` variable.

### Populate the Collection

```vb
Dim qualifyingProducts As New Collection

For i = 1 To UBound(sales, 1)
    If sales(i, 3) >= 300 Then
        qualifyingProducts.Add sales(i, 2)
    End If
Next i
```

### Count and retrieve items

```vb
Debug.Print qualifyingProducts.Count
Debug.Print qualifyingProducts(1)
```

Output:

```text
6
Laptop
```

### Loop through the Collection

```vb
Dim product As Variant

For Each product In qualifyingProducts
    Debug.Print product
Next product
```

Output:

```text
Laptop
Monitor
Laptop
Monitor
Laptop
Monitor
```

### Remove an item

Temporarily insert this line before the `For Each` loop:

```vb
qualifyingProducts.Remove 1
```

Output from the loop:

```text
Monitor
Laptop
Monitor
Laptop
Monitor
```

Remove the temporary `.Remove` statement before continuing.

## 5. Dictionaries – Grouping and counting orders by product

**New requirement:** Count the number of orders worth $300 or more for each product.

Start again with the original `sales` array. Replace the previous `ProcessSales` procedure with the following implementation. The Dictionary is populated directly from the sales array, without an intermediate Collection.

### Create and populate the Dictionary

```vb
Sub ProcessSales()
    Dim sales As Variant
    Dim i As Long

    sales = ThisWorkbook.Worksheets("Sales").Range("A2:C8").Value2

    Dim orderCounts As Object
    Set orderCounts = CreateObject("Scripting.Dictionary")

    Dim product As Variant

    For i = 1 To UBound(sales, 1)
        If sales(i, 3) >= 300 Then
            product = sales(i, 2)

            If orderCounts.Exists(product) Then
                orderCounts(product) = orderCounts(product) + 1
            Else
                orderCounts.Add product, 1
            End If
        End If
    Next i

    For Each product In orderCounts.Keys
        Debug.Print product, orderCounts(product)
    Next product
End Sub
```

Expected output:

```text
Laptop          3
Monitor         3
```

The example uses late binding, so no manual reference to the Microsoft Scripting Runtime library is required.

## 6. Beyond VBA – The same concepts in Python

### Python Lists

```python
products = []

products.append("Laptop")
products.append("Monitor")
products.append("Laptop")

print(products)
```

Output:

```text
['Laptop', 'Monitor', 'Laptop']
```

### Python Dictionaries

Continue with the `products` list from the previous example.

```python
order_counts = {}

for product in products:
    if product in order_counts:
        order_counts[product] += 1
    else:
        order_counts[product] = 1

print(order_counts)
```

Output:

```text
{'Laptop': 2, 'Monitor': 1}
```

---

**Skills and Automation** – Excel VBA for Business Professionals
