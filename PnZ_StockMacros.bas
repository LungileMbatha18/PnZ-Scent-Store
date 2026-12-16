Attribute VB_Name = "modPnZ"
Option Explicit
'==============================================================
' PnZ Scents - stock, production, sales and stock-take macros
' Import: Alt+F11 > File > Import File. Save workbook as .xlsm.
' Then run SetupButtons once (Alt+F8).
'==============================================================

Private Function NextRow(ws As Worksheet) As Long
    NextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If NextRow < 2 Then NextRow = 2
End Function

Private Function IsWholePositive(v As Variant) As Boolean
    IsWholePositive = False
    If Len(CStr(v)) > 0 Then
        If IsNumeric(v) Then
            If v > 0 And v = Int(v) Then IsWholePositive = True
        End If
    End If
End Function

Private Function ProductExists(p As String) As Boolean
    ProductExists = (Application.WorksheetFunction.CountIf(Sheets("Products").Range("A2:A21"), p) > 0)
End Function

Public Function NextOrderRef() As String
    Dim c As Range, m As Long, v As Long
    For Each c In Sheets("Sales").Range("B2:B1001")
        If Left$(CStr(c.Value), 4) = "ORD-" Then
            v = Val(Mid$(CStr(c.Value), 5))
            If v > m Then m = v
        End If
    Next c
    NextOrderRef = "ORD-" & Format$(m + 1, "0000")
End Function

Public Sub AddSale()
    Dim q As Worksheet, s As Worksheet, r As Long, prod As String
    Dim qty As Long, disc As Double, stk As Double
    Set q = Sheets("Quick Entry"): Set s = Sheets("Sales")
    If Not IsDate(q.Range("B5").Value) Then MsgBox "Please enter a valid date.", vbExclamation: Exit Sub
    prod = Trim$(CStr(q.Range("B8").Value))
    If Not ProductExists(prod) Then MsgBox "Please choose a perfume from the list.", vbExclamation: Exit Sub
    If Not IsWholePositive(q.Range("B9").Value) Then MsgBox "Quantity must be a whole number above zero.", vbExclamation: Exit Sub
    qty = CLng(q.Range("B9").Value)
    If Len(CStr(q.Range("B10").Value)) > 0 And IsNumeric(q.Range("B10").Value) Then disc = CDbl(q.Range("B10").Value)
    If disc > 1 Then disc = disc / 100
    If disc < 0 Or disc >= 1 Then MsgBox "Discount must be between 0% and 99%.", vbExclamation: Exit Sub
    stk = Sheets("Products").Cells(Application.WorksheetFunction.Match(prod, Sheets("Products").Range("A2:A21"), 0) + 1, 12).Value
    If qty > stk Then
        If MsgBox("Only " & stk & " in stock for " & prod & ". Record this sale anyway?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If
    If Trim$(CStr(q.Range("B6").Value)) = "" Then q.Range("B6").Value = NextOrderRef()
    r = NextRow(s)
    s.Cells(r, 1).Value = CDate(q.Range("B5").Value)
    s.Cells(r, 2).Value = q.Range("B6").Value
    s.Cells(r, 3).Value = q.Range("B7").Value
    s.Cells(r, 4).Value = prod
    s.Cells(r, 5).Value = qty
    s.Cells(r, 7).Value = disc
    If IsNumeric(q.Range("B11").Value) Then s.Cells(r, 12).Value = q.Range("B11").Value
    s.Cells(r, 13).Value = q.Range("B12").Value
    s.Cells(r, 14).Value = q.Range("B13").Value
    q.Range("B8:B9").ClearContents
    q.Range("B10").Value = 0
    q.Range("B11").Value = 0   'delivery fee is charged once per order
    q.Range("B8").Select
    Application.StatusBar = "Sale line added to " & q.Range("B6").Value & " (row " & r & ")"
End Sub

Public Sub NewOrder()
    Dim q As Worksheet: Set q = Sheets("Quick Entry")
    q.Range("B5").Formula = "=TODAY()"
    q.Range("B6").Value = NextOrderRef()
    q.Range("B7:B9").ClearContents
    q.Range("B10").Value = 0
    q.Range("B11").Value = 0
    q.Range("B12").Value = "WhatsApp"
    q.Range("B13").Value = "Pending"
    q.Range("B7").Select
End Sub

Public Sub AddProduction()
    Dim q As Worksheet, p As Worksheet, r As Long, prod As String
    Set q = Sheets("Quick Entry"): Set p = Sheets("Production")
    If Not IsDate(q.Range("E5").Value) Then MsgBox "Please enter a valid date.", vbExclamation: Exit Sub
    prod = Trim$(CStr(q.Range("E6").Value))
    If Not ProductExists(prod) Then MsgBox "Please choose a perfume from the list.", vbExclamation: Exit Sub
    If Not IsWholePositive(q.Range("E7").Value) Then MsgBox "Quantity made must be a whole number above zero.", vbExclamation: Exit Sub
    r = NextRow(p)
    p.Cells(r, 1).Value = CDate(q.Range("E5").Value)
    p.Cells(r, 2).Value = prod
    p.Cells(r, 3).Value = CLng(q.Range("E7").Value)
    p.Cells(r, 4).Value = q.Range("E8").Value
    q.Range("E6:E8").ClearContents
    Application.StatusBar = "Production recorded for " & prod
End Sub

Public Sub AddExpense()
    Dim q As Worksheet, e As Worksheet, r As Long
    Set q = Sheets("Quick Entry"): Set e = Sheets("Expenses")
    If Not IsDate(q.Range("B18").Value) Then MsgBox "Please enter a valid date.", vbExclamation: Exit Sub
    If Trim$(CStr(q.Range("B19").Value)) = "" Then MsgBox "Please choose a category.", vbExclamation: Exit Sub
    If Not IsNumeric(q.Range("B21").Value) Or Len(CStr(q.Range("B21").Value)) = 0 Then MsgBox "Please enter the amount.", vbExclamation: Exit Sub
    If q.Range("B21").Value <= 0 Then MsgBox "Amount must be above zero.", vbExclamation: Exit Sub
    r = NextRow(e)
    e.Cells(r, 1).Value = CDate(q.Range("B18").Value)
    e.Cells(r, 2).Value = q.Range("B19").Value
    e.Cells(r, 3).Value = q.Range("B20").Value
    e.Cells(r, 4).Value = q.Range("B21").Value
    q.Range("B19:B21").ClearContents
    Application.StatusBar = "Expense recorded"
End Sub

Public Sub AddAdjustment()
    Dim q As Worksheet, a As Worksheet, r As Long, prod As String
    Set q = Sheets("Quick Entry"): Set a = Sheets("Adjustments")
    If Not IsDate(q.Range("E14").Value) Then MsgBox "Please enter a valid date.", vbExclamation: Exit Sub
    prod = Trim$(CStr(q.Range("E15").Value))
    If Not ProductExists(prod) Then MsgBox "Please choose a perfume from the list.", vbExclamation: Exit Sub
    If Not IsNumeric(q.Range("E16").Value) Or Len(CStr(q.Range("E16").Value)) = 0 Then MsgBox "Enter the quantity (negative for a loss).", vbExclamation: Exit Sub
    If q.Range("E16").Value = 0 Or q.Range("E16").Value <> Int(q.Range("E16").Value) Then MsgBox "Quantity must be a non-zero whole number.", vbExclamation: Exit Sub
    r = NextRow(a)
    a.Cells(r, 1).Value = CDate(q.Range("E14").Value)
    a.Cells(r, 2).Value = prod
    a.Cells(r, 3).Value = CLng(q.Range("E16").Value)
    a.Cells(r, 4).Value = q.Range("E17").Value
    q.Range("E15:E16").ClearContents
    Application.StatusBar = "Adjustment recorded for " & prod
End Sub

Public Sub PostStockTake()
    Dim st As Worksheet, ad As Worksheet, i As Long, n As Long, r As Long
    Dim units As Double, vals As Double, counted As Long
    Set st = Sheets("Stock Take"): Set ad = Sheets("Adjustments")
    If Not IsDate(st.Range("B3").Value) Then MsgBox "Enter a valid count date in B3.", vbExclamation: Exit Sub
    For i = 5 To 24
        If Len(CStr(st.Cells(i, 3).Value)) > 0 Then
            If Not IsNumeric(st.Cells(i, 3).Value) Or st.Cells(i, 3).Value < 0 Then
                MsgBox "Counted quantity for " & st.Cells(i, 1).Value & " is not valid.", vbExclamation: Exit Sub
            End If
            counted = counted + 1
            If st.Cells(i, 4).Value <> 0 Then
                n = n + 1: units = units + st.Cells(i, 4).Value
                If IsNumeric(st.Cells(i, 5).Value) Then vals = vals + st.Cells(i, 5).Value
            End If
        End If
    Next i
    If counted = 0 Then MsgBox "Nothing has been counted yet.", vbInformation: Exit Sub
    If MsgBox(counted & " perfumes counted, " & n & " with differences." & vbCrLf & _
        "Net variance: " & units & " units (R" & Format$(vals, "#,##0.00") & " at cost)." & vbCrLf & vbCrLf & _
        "Post these differences to the Adjustments log?", vbYesNo + vbQuestion, "Post stock take") = vbNo Then Exit Sub
    For i = 5 To 24
        If Len(CStr(st.Cells(i, 3).Value)) > 0 Then
            If st.Cells(i, 4).Value <> 0 Then
                r = NextRow(ad)
                ad.Cells(r, 1).Value = CDate(st.Range("B3").Value)
                ad.Cells(r, 2).Value = st.Cells(i, 1).Value
                ad.Cells(r, 3).Value = st.Cells(i, 4).Value
                ad.Cells(r, 4).Value = "Stock take " & Format$(st.Range("B3").Value, "yyyy-mm-dd")
            End If
        End If
    Next i
    st.Range("C5:C24").ClearContents
    st.Range("F5:F24").ClearContents
    MsgBox "Stock take posted. System stock now matches your count.", vbInformation
End Sub

Public Sub ClearCounts()
    Sheets("Stock Take").Range("C5:C24,F5:F24").ClearContents
End Sub

Public Sub ToggleBlindCount()
    'Hides expected qty and variance so the counter is not biased
    Dim h As Boolean
    h = Not Sheets("Stock Take").Columns("B").Hidden
    Sheets("Stock Take").Range("B:B,D:E").EntireColumn.Hidden = h
    Application.StatusBar = IIf(h, "Blind count ON (expected quantities hidden)", "Blind count OFF")
End Sub

Public Sub LowStockAlert()
    Dim p As Worksheet, i As Long, msg As String
    Set p = Sheets("Products")
    For i = 2 To 21
        If p.Cells(i, 14).Value <> "OK" Then msg = msg & p.Cells(i, 1).Value & ": " & p.Cells(i, 12).Value & " left (" & p.Cells(i, 14).Value & ")" & vbCrLf
    Next i
    If msg = "" Then
        MsgBox "All perfumes are above their reorder level.", vbInformation, "Stock check"
    Else
        MsgBox "Needs attention:" & vbCrLf & vbCrLf & msg, vbExclamation, "Stock check"
    End If
End Sub

Public Sub RefreshDashboard()
    Application.CalculateFull
    Sheets("Dashboard").Activate
End Sub

Public Sub SaveBackup()
    If ThisWorkbook.Path = "" Then MsgBox "Save the workbook first.", vbExclamation: Exit Sub
    ThisWorkbook.SaveCopyAs ThisWorkbook.Path & "\Backup_" & Format$(Now, "yyyymmdd_hhnn") & ".xlsm"
    MsgBox "Backup saved next to this file.", vbInformation
End Sub

Private Sub AddBtn(ws As Worksheet, anchor As String, caption As String, macro As String, w As Double)
    Dim rg As Range, b As Shape
    Set rg = ws.Range(anchor)
    Set b = ws.Shapes.AddShape(msoShapeRoundedRectangle, rg.Left + 2, rg.Top + 2, w, rg.Height - 4)
    b.Name = "btn_" & macro
    b.Fill.ForeColor.RGB = RGB(181, 80, 15)
    b.Line.Visible = msoFalse
    With b.TextFrame2.TextRange
        .Text = caption
        .Font.Size = 10
        .Font.Bold = msoTrue
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End With
    b.OnAction = macro
End Sub

Public Sub SetupButtons()
    Dim ws As Worksheet, sh As Shape, i As Long
    For Each ws In ThisWorkbook.Worksheets
        For i = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
        Next i
    Next ws
    Set ws = Sheets("Quick Entry")
    ws.Rows(14).RowHeight = 26: ws.Rows(9).RowHeight = 20
    AddBtn ws, "A14", "Add sale line", "AddSale", 150
    AddBtn ws, "B14", "New order", "NewOrder", 120
    AddBtn ws, "D9", "Add production", "AddProduction", 150
    AddBtn ws, "D18", "Add adjustment", "AddAdjustment", 150
    ws.Rows(22).RowHeight = 26
    AddBtn ws, "A22", "Add expense", "AddExpense", 150
    Set ws = Sheets("Stock Take")
    AddBtn ws, "H5", "Post stock take", "PostStockTake", 140
    AddBtn ws, "H7", "Clear counts", "ClearCounts", 140
    AddBtn ws, "H9", "Blind count on/off", "ToggleBlindCount", 140
    Set ws = Sheets("Dashboard")
    AddBtn ws, "D2", "Refresh", "RefreshDashboard", 110
    AddBtn ws, "E2", "Low stock check", "LowStockAlert", 140
    AddBtn ws, "G2", "Backup", "SaveBackup", 90
    MsgBox "Buttons added.", vbInformation
End Sub

'--------------------------------------------------------------
' OPTIONAL: paste into the ThisWorkbook module to get a low-stock
' alert every time the file opens.
'   Private Sub Workbook_Open()
'       LowStockAlert
'   End Sub
'--------------------------------------------------------------
