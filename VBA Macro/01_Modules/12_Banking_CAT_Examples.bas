Attribute VB_Name = "mod12_Banking_CAT"
Option Explicit
'====================================================================
' 12_Banking_CAT_Examples - real professional tasks for Amit:
' exposure summary, loss ratio, DQ report, EMI, reconciliation
'====================================================================

Sub ExposureSummaryByState()
    ' Data sheet: A=ID B=State C=Occupancy D=TIV E=Premium F=Loss
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Data")
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant: arr = ws.Range("A2:F" & lngLast).Value
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim r As Long, strState As String, arrAgg As Variant
    For r = 1 To UBound(arr, 1)
        strState = CStr(arr(r, 2))
        If Not dict.Exists(strState) Then dict.Add strState, Array(0, 0, 0, 0)
        arrAgg = dict(strState)
        arrAgg(0) = arrAgg(0) + 1                 ' count
        arrAgg(1) = arrAgg(1) + Val(arr(r, 4))    ' TIV
        arrAgg(2) = arrAgg(2) + Val(arr(r, 5))    ' premium
        arrAgg(3) = arrAgg(3) + Val(arr(r, 6))    ' loss
        dict(strState) = arrAgg
    Next r
    Dim wsOut As Worksheet
    On Error Resume Next
    Set wsOut = ThisWorkbook.Worksheets("Summary")
    On Error GoTo 0
    If wsOut Is Nothing Then
        Set wsOut = ThisWorkbook.Worksheets.Add
        wsOut.Name = "Summary"
    End If
    wsOut.Cells.Clear
    wsOut.Range("A1:F1").Value = Array("State", "Locations", "Total TIV", _
                                       "Premium", "Loss", "Loss Ratio")
    Dim k As Variant, lngRow As Long: lngRow = 2
    For Each k In dict.Keys
        arrAgg = dict(k)
        wsOut.Cells(lngRow, 1).Value = k
        wsOut.Cells(lngRow, 2).Value = arrAgg(0)
        wsOut.Cells(lngRow, 3).Value = arrAgg(1)
        wsOut.Cells(lngRow, 4).Value = arrAgg(2)
        wsOut.Cells(lngRow, 5).Value = arrAgg(3)
        If arrAgg(2) <> 0 Then wsOut.Cells(lngRow, 6).Value = arrAgg(3) / arrAgg(2)
        lngRow = lngRow + 1
    Next k
    wsOut.Range("C2:E" & lngRow - 1).NumberFormat = "#,##0"
    wsOut.Range("F2:F" & lngRow - 1).NumberFormat = "0.0%"
    wsOut.Columns.AutoFit
    MsgBox "Exposure summary ready on Summary sheet.", vbInformation
End Sub

Function EMI(dblPrincipal As Double, dblAnnualRate As Double, lngMonths As Long) As Double
    Dim dblR As Double: dblR = dblAnnualRate / 12 / 100
    If dblR = 0 Then EMI = dblPrincipal / lngMonths: Exit Function
    EMI = dblPrincipal * dblR * (1 + dblR) ^ lngMonths / ((1 + dblR) ^ lngMonths - 1)
End Function

Sub EmiDemo()
    MsgBox "EMI for Rs.10 lakh, 9%, 5 years = Rs." & _
           Format(EMI(1000000, 9, 60), "#,##0"), vbInformation
    ' Excel formula way: =PMT(9%/12,60,-1000000)
End Sub

Function LossRatio(dblLoss As Double, dblPremium As Double) As Double
    If dblPremium = 0 Then LossRatio = 0 Else LossRatio = dblLoss / dblPremium
End Function

Function AAL(arrLosses As Variant) As Double
    ' Average Annual Loss from yearly losses array
    Dim i As Long, dblSum As Double, lngCount As Long
    For i = LBound(arrLosses) To UBound(arrLosses)
        dblSum = dblSum + Val(arrLosses(i)): lngCount = lngCount + 1
    Next i
    If lngCount > 0 Then AAL = dblSum / lngCount
End Function

Sub Top10LocationsByTIV()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Data")
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Range("A1:F" & lngLast).Sort Key1:=ws.Range("D1"), _
        Order1:=xlDescending, Header:=xlYes
    ws.Range("A1:F11").Copy Destination:=ThisWorkbook.Worksheets("Summary").Range("A1")
    MsgBox "Top 10 locations copied (header + 10).", vbInformation
End Sub
