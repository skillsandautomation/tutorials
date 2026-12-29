# Excel VBA Invoice Reconciliation: Combining Arrays, Dictionaries, Collections & Classes

## Workbook setup

Save the workbook as `.xlsm`. Create the following three worksheets, starting at cell A1.

### Invoices

| Invoice ID | Customer | Amount |
| --- | --- | --- |
| INV001 | ABC Ltd | 1000 |
| INV002 | XYZ Ltd | 800 |
| INV003 | ABC Ltd | 500 |
| INV004 | PQR Ltd | 600 |
| INV005 | XYZ Ltd | 400 |

### Payments

| Payment ID | Invoice ID | Amount |
| --- | --- | --- |
| PAY001 | INV001 | 600 |
| PAY002 | INV002 | 800 |
| PAY003 | INV001 | 400 |
| PAY004 | INV003 | 200 |
| PAY005 | INV005 | 450 |
| PAY006 | INV999 | 100 |

### Reconciliation

| Invoice ID | Customer | Amount | Paid | Balance | Count | Status |
| --- | --- | --- | --- | --- | --- | --- |

Format Amount, Paid and Balance as currency where applicable. The sample ranges are fixed in the code.

## Class module: `clsInvoice`

Insert a Class Module and name it `clsInvoice`.

```vb
Option Explicit

Public Customer As String
Public Amount As Currency

Private mPayments As Collection
Private mPaid As Currency

Private Sub Class_Initialize()
    Set mPayments = New Collection
End Sub

Public Sub AddPayment(ByVal payment As Currency)
    mPayments.Add payment
    mPaid = mPaid + payment
End Sub

Public Property Get Paid() As Currency
    Paid = mPaid
End Property

Public Property Get Balance() As Currency
    Balance = Amount - mPaid
End Property

Public Property Get PaymentCount() As Long
    PaymentCount = mPayments.Count
End Property

Public Property Get PaymentAmount(ByVal position As Long) As Currency
    PaymentAmount = mPayments(position)
End Property

Public Property Get Status() As String
    Select Case True
        Case Balance < 0
            Status = "Overpaid"
        Case Balance = 0
            Status = "Paid"
        Case Paid = 0
            Status = "Unpaid"
        Case Else
            Status = "Partial"
    End Select
End Property
```

## Standard module: `modReconciliation`

Insert a standard module. Run `TestInvoice` to test the class, then run `ReconcileInvoices` to generate the report. Unmatched payments are printed to the Immediate Window.

```vb
Option Explicit

Sub TestInvoice()
    Dim invoice As clsInvoice
    Set invoice = New clsInvoice

    invoice.Customer = "ABC Ltd"
    invoice.Amount = 1000

    invoice.AddPayment 600
    Debug.Print invoice.Balance
    Debug.Print invoice.Status

    invoice.AddPayment 400
    Debug.Print invoice.Balance
    Debug.Print invoice.Status
    Debug.Print invoice.PaymentCount
End Sub

Sub ReconcileInvoices()
    Dim invoiceData As Variant
    Dim paymentData As Variant
    Dim invoices As Object
    Dim i As Long

    invoiceData = ThisWorkbook.Worksheets("Invoices") _
                  .Range("A2:C6").Value2

    paymentData = ThisWorkbook.Worksheets("Payments") _
                  .Range("A2:C7").Value2

    Set invoices = CreateObject("Scripting.Dictionary")

    Dim invoice As clsInvoice

    For i = 1 To UBound(invoiceData, 1)
        Set invoice = New clsInvoice

        invoice.Customer = invoiceData(i, 2)
        invoice.Amount = CCur(invoiceData(i, 3))

        invoices.Add CStr(invoiceData(i, 1)), invoice
    Next i

    Dim invoiceID As String

    For i = 1 To UBound(paymentData, 1)
        invoiceID = CStr(paymentData(i, 2))

        If invoices.Exists(invoiceID) Then
            Set invoice = invoices(invoiceID)
            invoice.AddPayment CCur(paymentData(i, 3))
        Else
            Debug.Print "Unmatched payment: " & _
                        paymentData(i, 1) & " - " & invoiceID
        End If
    Next i

    Dim output() As Variant
    Dim key As Variant

    ReDim output(1 To invoices.Count, 1 To 7)

    i = 0
    For Each key In invoices.Keys
        i = i + 1
        Set invoice = invoices(key)

        output(i, 1) = key
        output(i, 2) = invoice.Customer
        output(i, 3) = invoice.Amount
        output(i, 4) = invoice.Paid
        output(i, 5) = invoice.Balance
        output(i, 6) = invoice.PaymentCount
        output(i, 7) = invoice.Status
    Next key

    ThisWorkbook.Worksheets("Reconciliation") _
        .Range("A2").Resize(invoices.Count, 7).Value = output
End Sub
```
