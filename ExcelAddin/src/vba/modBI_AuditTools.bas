Attribute VB_Name = "modBI_AuditTools"
Option Explicit

' Audit tools added in v1.1.0. Amounts are handled as Decimal (CDec) so products,
' allocations and balances carry no binary floating-point error.

' Day-count basis for BI_ProductInterest when the caller leaves DayBasis blank.
' TODO(verify): the basis is a matter of the bank's terms / account agreement, not statute;
' 365 is the common Indian bank practice. Users can pass 360 or 366 explicitly. As at 2026-10-20.
Private Const BI_DEFAULT_DAY_BASIS As Long = 365

Private Function BI_AT_To2D(ByVal source As Variant) As Variant
    Dim data As Variant, result() As Variant
    If TypeName(source) = "Range" Then
        data = source.Value2
        If Not IsArray(data) Then
            ReDim result(1 To 1, 1 To 1)
            result(1, 1) = data
            data = result
        End If
    ElseIf IsArray(source) Then
        data = source
    Else
        ReDim result(1 To 1, 1 To 1)
        result(1, 1) = source
        data = result
    End If
    BI_AT_To2D = data
End Function

' Flattens a single row or column to a 1-based vector of Variants.
Private Function BI_AT_Vector(ByVal source As Variant) As Variant
    Dim data As Variant, result() As Variant, r As Long, c As Long, n As Long
    data = BI_AT_To2D(source)
    ReDim result(1 To UBound(data, 1) * UBound(data, 2))
    For r = 1 To UBound(data, 1)
        For c = 1 To UBound(data, 2)
            n = n + 1
            result(n) = data(r, c)
        Next c
    Next r
    BI_AT_Vector = result
End Function

Private Function BI_AT_Amount(ByVal value As Variant, ByVal what As String, ByVal rowNo As Long) As Variant
    If IsEmpty(value) Or (VarType(value) = vbString And Len(Trim$(CStr(value))) = 0) Then
        BI_AT_Amount = CDec(0)
    ElseIf IsNumeric(value) Then
        BI_AT_Amount = CDec(value)
    Else
        Err.Raise vbObjectError + 801, "BeIndian", what & " in row " & rowNo & " is not a number: " & CStr(value)
    End If
End Function

Private Function BI_AT_Date(ByVal value As Variant, ByVal rowNo As Long) As Date
    If IsNumeric(value) And Not IsEmpty(value) Then
        BI_AT_Date = CDate(CDbl(value))
    ElseIf IsDate(value) Then
        BI_AT_Date = CDate(value)
    Else
        Err.Raise vbObjectError + 802, "BeIndian", "Date in row " & rowNo & " is not a valid date: " & CStr(value)
    End If
End Function

Private Function BI_AT_FirstDate(ByVal source As Variant) As Date
    Dim v As Variant
    v = BI_AT_Vector(source)
    BI_AT_FirstDate = BI_AT_Date(v(1), 1)
End Function

' Half-up rounding on Decimal; VBA's Round() is banker's rounding.
Private Function BI_AT_Round2(ByVal value As Variant) As Variant
    If value >= 0 Then
        BI_AT_Round2 = Int(CDec(value) * 100 + CDec(0.5)) / 100
    Else
        BI_AT_Round2 = -Int(-CDec(value) * 100 + CDec(0.5)) / 100
    End If
End Function

'/**
' * Description: Returns the top N rows by value within each category, largest first.
' * Parameters: Data - Source table; ValueColumn - Column number of the values to rank;
' *             CategoryColumn - Column number of the category; N - Rows per category;
' *             HasHeader - Optional TRUE when row 1 is a header (kept on top, not ranked).
' * Returns: Table rows grouped by category (first-appearance order), descending by value
' *          within each category. Rows tied with the Nth value are all included.
' */
Public Function BI_TopNByCategory(ByVal Data As Variant, ByVal ValueColumn As Long, ByVal CategoryColumn As Long, ByVal N As Long, Optional ByVal HasHeader As Boolean = False) As Variant
    On Error GoTo ErrHandler
    Dim src As Variant, firstRow As Long, r As Long, c As Long, i As Long, j As Long
    Dim groups As Object, order As Collection, key As String
    Dim idx() As Long, vals() As Variant, cnt As Long, tmpL As Long, tmpV As Variant
    Dim picked As Collection, item As Variant, result() As Variant, outRow As Long, cutoff As Variant

    src = BI_AT_To2D(Data)
    If ValueColumn < 1 Or ValueColumn > UBound(src, 2) Then Err.Raise vbObjectError + 811, "BeIndian", "ValueColumn must be between 1 and " & UBound(src, 2) & "."
    If CategoryColumn < 1 Or CategoryColumn > UBound(src, 2) Then Err.Raise vbObjectError + 812, "BeIndian", "CategoryColumn must be between 1 and " & UBound(src, 2) & "."
    If N < 1 Then Err.Raise vbObjectError + 813, "BeIndian", "N must be 1 or more."
    firstRow = IIf(HasHeader, 2, 1)
    If UBound(src, 1) < firstRow Then Err.Raise vbObjectError + 814, "BeIndian", "No data rows below the header."

    Set groups = CreateObject("Scripting.Dictionary")
    Set order = New Collection
    For r = firstRow To UBound(src, 1)
        key = UCase$(Trim$(CStr(src(r, CategoryColumn))))
        If Not groups.Exists(key) Then
            groups.Add key, New Collection
            order.Add key
        End If
        groups(key).Add r
    Next r

    Set picked = New Collection
    For Each item In order
        cnt = groups(item).Count
        ReDim idx(1 To cnt): ReDim vals(1 To cnt)
        For i = 1 To cnt
            idx(i) = groups(item)(i)
            vals(i) = BI_AT_Amount(src(idx(i), ValueColumn), "Value", idx(i))
        Next i
        ' Stable insertion sort, descending: equal values keep their original row order.
        For i = 2 To cnt
            tmpV = vals(i): tmpL = idx(i): j = i - 1
            Do While j >= 1
                If vals(j) >= tmpV Then Exit Do
                vals(j + 1) = vals(j): idx(j + 1) = idx(j): j = j - 1
            Loop
            vals(j + 1) = tmpV: idx(j + 1) = tmpL
        Next i
        cutoff = vals(IIf(N < cnt, N, cnt))
        For i = 1 To cnt
            If i <= N Or vals(i) = cutoff Then picked.Add idx(i) Else Exit For
        Next i
    Next item

    ReDim result(1 To picked.Count + firstRow - 1, 1 To UBound(src, 2))
    If HasHeader Then
        For c = 1 To UBound(src, 2): result(1, c) = src(1, c): Next c
    End If
    outRow = firstRow - 1
    For Each item In picked
        outRow = outRow + 1
        For c = 1 To UBound(src, 2): result(outRow, c) = src(item, c): Next c
    Next item
    BI_TopNByCategory = result
    Exit Function
ErrHandler:
    If Err.Number >= vbObjectError + 800 And Err.Number < vbObjectError + 900 Then BI_TopNByCategory = "Error: " & Err.Description Else BI_TopNByCategory = CVErr(xlErrValue)
End Function

'/**
' * Description: Interest by the product (daily balance) method on a list of dated balances.
' *              Each balance runs from its date until the day before the next date; the last
' *              balance runs to PeriodEnd inclusive. Product = balance x days.
' * Parameters: Dates - Balance dates in ascending order; Balances - Closing balance on each date;
' *             PeriodEnd - Last day of the interest period; AnnualRate - Rate as decimal (0.04 = 4%);
' *             DayBasis - Optional days in year (blank = 365);
' *             IgnoreNegative - Optional; TRUE (default) gives zero product for negative balances,
' *             FALSE keeps the sign so negative balances reduce the total.
' * Returns: Date, Balance, Days, Product table followed by Total products and Interest.
' *          Interest = Total products x AnnualRate / DayBasis, rounded half-up to 2 decimals.
' */
Public Function BI_ProductInterest(ByVal Dates As Variant, ByVal Balances As Variant, ByVal PeriodEnd As Variant, ByVal AnnualRate As Double, Optional ByVal DayBasis As Variant, Optional ByVal IgnoreNegative As Boolean = True) As Variant
    On Error GoTo ErrHandler
    Dim d As Variant, b As Variant, n As Long, i As Long, basis As Long
    Dim dt() As Date, bal() As Variant, endDate As Date, days As Long
    Dim product As Variant, total As Variant, result() As Variant

    d = BI_AT_Vector(Dates)
    b = BI_AT_Vector(Balances)
    n = UBound(d)
    If UBound(b) <> n Then Err.Raise vbObjectError + 821, "BeIndian", "Dates and Balances must have the same number of cells."
    If IsMissing(DayBasis) Or IsEmpty(DayBasis) Then basis = BI_DEFAULT_DAY_BASIS Else basis = CLng(DayBasis)
    If basis <= 0 Then Err.Raise vbObjectError + 822, "BeIndian", "DayBasis must be positive (365, 366 or 360)."
    endDate = BI_AT_FirstDate(PeriodEnd)

    ReDim dt(1 To n): ReDim bal(1 To n)
    For i = 1 To n
        dt(i) = BI_AT_Date(d(i), i)
        bal(i) = BI_AT_Amount(b(i), "Balance", i)
        If i > 1 Then
            If dt(i) < dt(i - 1) Then Err.Raise vbObjectError + 823, "BeIndian", "Dates must be in ascending order (row " & i & ")."
        End If
    Next i
    If endDate < dt(n) Then Err.Raise vbObjectError + 824, "BeIndian", "PeriodEnd is before the last balance date."

    ReDim result(1 To n + 4, 1 To 4)
    result(1, 1) = "Date": result(1, 2) = "Balance": result(1, 3) = "Days": result(1, 4) = "Product"
    total = CDec(0)
    For i = 1 To n
        If i < n Then days = dt(i + 1) - dt(i) Else days = endDate - dt(i) + 1
        If IgnoreNegative And bal(i) < 0 Then product = CDec(0) Else product = bal(i) * days
        total = total + product
        result(i + 1, 1) = dt(i): result(i + 1, 2) = bal(i): result(i + 1, 3) = days: result(i + 1, 4) = product
    Next i
    result(n + 2, 1) = "Total products": result(n + 2, 4) = total
    result(n + 3, 1) = "Rate / Day basis": result(n + 3, 2) = AnnualRate: result(n + 3, 3) = basis
    result(n + 4, 1) = "Interest": result(n + 4, 4) = BI_AT_Round2(total * CDec(AnnualRate) / basis)
    BI_ProductInterest = result
    Exit Function
ErrHandler:
    If Err.Number >= vbObjectError + 800 And Err.Number < vbObjectError + 900 Then BI_ProductInterest = "Error: " & Err.Description Else BI_ProductInterest = CVErr(xlErrValue)
End Function

'/**
' * Description: Bill-to-bill FIFO settlement for one debtor ledger. Each receipt settles the
' *              oldest open bills first; receipts in excess wait as an advance and settle the
' *              next bills raised.
' * Parameters: Dates - Transaction dates; Refs - Bill / voucher references;
' *             Debits - Bill amounts; Credits - Receipts and credit notes;
' *             AsOnDate - Optional date for ageing open bills (blank = last transaction date);
' *             OnlyUnsettled - Optional TRUE to list only bills with a balance.
' * Returns: Bill Date, Bill Ref, Bill Amount, Settled, Balance, Status, Last Receipt, Days
' *          (days to settle for settled bills, age as on AsOnDate for open bills), then totals.
' */
Public Function BI_DebtorsFIFO(ByVal Dates As Variant, ByVal Refs As Variant, ByVal Debits As Variant, ByVal Credits As Variant, Optional ByVal AsOnDate As Variant, Optional ByVal OnlyUnsettled As Boolean = False) As Variant
    On Error GoTo ErrHandler
    Dim d As Variant, rf As Variant, dr As Variant, cr As Variant, n As Long, i As Long, j As Long, k As Long
    Dim dt() As Date, ord() As Long, tmp As Long, asOn As Date
    Dim billDate() As Date, billRef() As Variant, billAmt() As Variant, billSettled() As Variant, billLast() As Variant
    Dim billCount As Long, openFrom As Long, pool As Variant, debitValue As Variant, creditValue As Variant
    Dim applyAmt As Variant, remaining As Variant, outCount As Long, result() As Variant, r As Long
    Dim totalOutstanding As Variant, bal As Variant

    d = BI_AT_Vector(Dates): rf = BI_AT_Vector(Refs): dr = BI_AT_Vector(Debits): cr = BI_AT_Vector(Credits)
    n = UBound(d)
    If UBound(rf) <> n Or UBound(dr) <> n Or UBound(cr) <> n Then Err.Raise vbObjectError + 831, "BeIndian", "Dates, Refs, Debits and Credits must have the same number of rows."

    ReDim dt(1 To n): ReDim ord(1 To n)
    For i = 1 To n
        dt(i) = BI_AT_Date(d(i), i)
        ord(i) = i
    Next i
    ' Stable sort by date: same-date entries are processed in sheet order.
    For i = 2 To n
        tmp = ord(i): j = i - 1
        Do While j >= 1
            If dt(ord(j)) <= dt(tmp) Then Exit Do
            ord(j + 1) = ord(j): j = j - 1
        Loop
        ord(j + 1) = tmp
    Next i
    If IsMissing(AsOnDate) Or IsEmpty(AsOnDate) Then asOn = dt(ord(n)) Else asOn = BI_AT_FirstDate(AsOnDate)

    ReDim billDate(1 To n): ReDim billRef(1 To n): ReDim billAmt(1 To n): ReDim billSettled(1 To n): ReDim billLast(1 To n)
    openFrom = 1: pool = CDec(0)
    For k = 1 To n
        i = ord(k)
        debitValue = BI_AT_Amount(dr(i), "Debit", i)
        creditValue = BI_AT_Amount(cr(i), "Credit", i)
        If debitValue < 0 Or creditValue < 0 Then Err.Raise vbObjectError + 832, "BeIndian", "Row " & i & " has a negative amount. Enter bills in Debits and receipts / credit notes in Credits as positive numbers."
        If debitValue > 0 Then
            billCount = billCount + 1
            billDate(billCount) = dt(i): billRef(billCount) = rf(i)
            billAmt(billCount) = debitValue: billSettled(billCount) = CDec(0): billLast(billCount) = Empty
            If pool > 0 Then
                applyAmt = IIf(pool < debitValue, pool, debitValue)
                billSettled(billCount) = applyAmt: billLast(billCount) = dt(i)
                pool = pool - applyAmt
            End If
        End If
        If creditValue > 0 Then
            remaining = creditValue
            Do While remaining > 0 And openFrom <= billCount
                bal = billAmt(openFrom) - billSettled(openFrom)
                If bal <= 0 Then
                    openFrom = openFrom + 1
                Else
                    applyAmt = IIf(remaining < bal, remaining, bal)
                    billSettled(openFrom) = billSettled(openFrom) + applyAmt
                    billLast(openFrom) = dt(i)
                    remaining = remaining - applyAmt
                    If billSettled(openFrom) >= billAmt(openFrom) Then openFrom = openFrom + 1
                End If
            Loop
            pool = pool + remaining
        End If
        Do While openFrom <= billCount
            If billSettled(openFrom) < billAmt(openFrom) Then Exit Do
            openFrom = openFrom + 1
        Loop
    Next k

    totalOutstanding = CDec(0)
    For i = 1 To billCount
        bal = billAmt(i) - billSettled(i)
        totalOutstanding = totalOutstanding + bal
        If Not OnlyUnsettled Or bal > 0 Then outCount = outCount + 1
    Next i

    ReDim result(1 To outCount + 4, 1 To 8)
    result(1, 1) = "Bill Date": result(1, 2) = "Bill Ref": result(1, 3) = "Bill Amount": result(1, 4) = "Settled"
    result(1, 5) = "Balance": result(1, 6) = "Status": result(1, 7) = "Last Receipt": result(1, 8) = "Days"
    r = 1
    For i = 1 To billCount
        bal = billAmt(i) - billSettled(i)
        If Not OnlyUnsettled Or bal > 0 Then
            r = r + 1
            result(r, 1) = billDate(i): result(r, 2) = billRef(i): result(r, 3) = billAmt(i)
            result(r, 4) = billSettled(i): result(r, 5) = bal: result(r, 7) = billLast(i)
            If bal = 0 Then
                result(r, 6) = "Settled": result(r, 8) = CLng(CDate(billLast(i)) - billDate(i))
            Else
                result(r, 6) = IIf(billSettled(i) > 0, "Part settled", "Open"): result(r, 8) = CLng(asOn - billDate(i))
            End If
        End If
    Next i
    result(r + 1, 1) = "Total outstanding": result(r + 1, 5) = totalOutstanding
    result(r + 2, 1) = "Unadjusted credit (advance)": result(r + 2, 5) = pool
    result(r + 3, 1) = "Net receivable as on": result(r + 3, 2) = asOn: result(r + 3, 5) = totalOutstanding - pool
    BI_DebtorsFIFO = result
    Exit Function
ErrHandler:
    If Err.Number >= vbObjectError + 800 And Err.Number < vbObjectError + 900 Then BI_DebtorsFIFO = "Error: " & Err.Description Else BI_DebtorsFIFO = CVErr(xlErrValue)
End Function
