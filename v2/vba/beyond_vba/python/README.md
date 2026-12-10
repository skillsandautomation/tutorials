# Python for Excel VBA Developers

**Skills and Automation | Learn Python in 20 Minutes**

The Python code examples from the tutorial, in the order they appear in the video. We build on familiar Excel VBA programming concepts before combining them into a practical sales reporting project.

## Online Python editor

Follow along without installing Python:

- [Programiz Online Python Compiler](https://www.programiz.com/python-programming/online-compiler/)
- [Official Python Tutorial](https://docs.python.org/3/tutorial/)

Each numbered section starts with a fresh editor unless otherwise stated. Within a section, add the code blocks in order, except where a replacement is indicated.

## Contents

1. [Hello, Python!](#1-hello-python)
2. [Variables and data types](#2-variables-and-data-types)
3. [Conditions and indentation](#3-conditions-and-indentation)
4. [Lists and loops](#4-lists-and-loops)
5. [Dictionaries](#5-dictionaries)
6. [Functions](#6-functions)
7. [Practical project — sales order summary](#7-practical-project--sales-order-summary)
8. [Complete project code](#8-complete-project-code)

## 1. Hello, Python!

```python
print("Hello, Python!")
```

## 2. Variables and data types

### Create variables

```python
product = "Laptop"
quantity = 3
unit_price = 750.0
is_paid = True
```

### Inspect data types

```python
print(type(product))
print(type(quantity))
print(type(unit_price))
print(type(is_paid))
```

### Calculate and display the total

```python
total = quantity * unit_price
print(product, total)
```

## 3. Conditions and indentation

### If, elif and else

```python
total = 2250

if total >= 1000:
    print("High value")
elif total >= 300:
    print("Medium value")
else:
    print("Low value")
```

Change `total` to `450`, run the script, then change it to `80` and run again.

### Equality comparison

Keep `total = 80` and append:

```python
print(total == 80)
```

## 4. Lists and loops

### Create a list

```python
products = ["Laptop", "Monitor", "Laptop"]
print(products)
```

### Access an element, append an element and get the length

```python
print(products[0])
products.append("Keyboard")
print(len(products))
```

### Loop through the elements of a list

```python
for product in products:
    print(product)
```

### Loop using range

```python
for i in range(3):
    print(i)
```

## 5. Dictionaries

### Create a dictionary

```python
prices = {"Laptop": 750, "Monitor": 250}
```

### Retrieve a value using its key

```python
print(prices["Laptop"])
```

### Add a key and update an existing value

```python
prices["Keyboard"] = 80
prices["Laptop"] = 800
print(prices)
```

### Check whether a key exists

```python
if "Monitor" in prices:
    print(prices["Monitor"])
```

### Loop through keys and values

```python
for product, price in prices.items():
    print(product, price)
```

## 6. Functions

### Define a function

```python
def calculate_total(quantity, unit_price):
    return quantity * unit_price
```

### Call the function

```python
total = calculate_total(3, 750)
print(total)
```

### Reuse the function with different arguments

```python
print(calculate_total(2, 250))
```

## 7. Practical project — sales order summary

Start with a fresh editor. Build the project incrementally using the following steps.

### Step 1 — Create a list of dictionaries

```python
orders = [
    {"id": 101, "product": "Laptop", "amount": 1200},
    {"id": 102, "product": "Monitor", "amount": 250},
    {"id": 103, "product": "Laptop", "amount": 900},
    {"id": 104, "product": "Keyboard", "amount": 80}
]
```

### Step 2 — Access individual orders and fields

Temporarily add this line and run the script:

```python
print(orders[0])
```

Replace that line with the following and run again:

```python
print(orders[0]["product"])
```

Remove the temporary `print` statement before continuing.

### Step 3 — Filter high-value orders

Display orders with an amount greater than 300.

```python
for order in orders:
    if order["amount"] > 300:
        print(order["id"], order["product"])
```

### Step 4 — Aggregate sales by product

Keep the orders list and filter loop. Add the following function, which aggregates all orders, not just the filtered orders.

```python
def summarise_orders(orders):
    summary = {}

    for order in orders:
        product = order["product"]
        amount = order["amount"]

        if product not in summary:
            summary[product] = 0

        summary[product] += amount

    return summary
```

### Step 5 — Call the function and inspect the result

```python
sales_by_product = summarise_orders(orders)
print(sales_by_product)
```

Expected dictionary:

```text
{'Laptop': 2100, 'Monitor': 250, 'Keyboard': 80}
```

### Step 6 — Format the sales report

Keep the function call and replace only `print(sales_by_product)` with:

```python
print("Sales by product:")
for product, total in sales_by_product.items():
    print(f"{product}: ${total:,.2f}")
```

## 8. Complete project code

```python
orders = [
    {"id": 101, "product": "Laptop", "amount": 1200},
    {"id": 102, "product": "Monitor", "amount": 250},
    {"id": 103, "product": "Laptop", "amount": 900},
    {"id": 104, "product": "Keyboard", "amount": 80}
]

for order in orders:
    if order["amount"] > 300:
        print(order["id"], order["product"])


def summarise_orders(orders):
    summary = {}

    for order in orders:
        product = order["product"]
        amount = order["amount"]

        if product not in summary:
            summary[product] = 0

        summary[product] += amount

    return summary


sales_by_product = summarise_orders(orders)
print("Sales by product:")
for product, total in sales_by_product.items():
    print(f"{product}: ${total:,.2f}")
```

### Expected output

```text
101 Laptop
103 Laptop
Sales by product:
Laptop: $2,100.00
Monitor: $250.00
Keyboard: $80.00
```

---

**Skills and Automation** — Practical programming and automation tutorials for business professionals.
