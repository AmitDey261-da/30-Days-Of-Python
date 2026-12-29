Attribute VB_Name = "mod09_Data_Analysis"
Option Explicit
'====================================================================
' 09_Data_Analysis - sort, filter, duplicates, summary stats,
' cleaning, reconciliation, DQ checks (your daily CAT work in VBA)
'====================================================================

Sub SortData()
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim rng As Range: Set rng = ws.Range("A1").CurrentRegion
    rng.Sort Key1:=ws.Range("A1"), Order1:=xlAscending, _
             Key2:=ws.Range("C1"), Order2:=xlDescending, Header:=xlYes
End Sub

Sub FilterData()
    Dim ws As Worksheet: Set ws = ActiveSheet
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").CurrentRegion.AutoFilter Field:=1, Criteria1:="FL"
    ' Multiple criteria / wildcards / dates:
    ' .AutoFilter Field:=3, Criteria1:=">100000"
    ' .AutoFilter Field:=2, Criteria1:="*Wood*"
    ' Copy visible to new sheet:
    ws.Range("A1").CurrentRegion.SpecialCells(xlCellTypeVisible).Copy _
        Destination:=ThisWorkbook.Worksheets("Report").Range("A1")
    ws.AutoFilterMode = False
End Sub

Sub RemoveDuplicatesDemo()
    ActiveSheet.Range("A1").CurrentRegion.RemoveDuplicates _
        Columns:=Array(1, 2), Header:=xlYes
End Sub

Sub SummaryStatistics()
    Dim rng As Range: Set rng = Range("C2:C1000")
    With Application.WorksheetFunction
        Debug.Print "Count", .Count(rng), "Sum", .Sum(rng)
        Debug.Print "Average", .Average(rng), "Median", .Median(rng)
        Debug.Print "Min", .Min(rng), "Max", .Max(rng)
        Debug.Print "StDev", .StDev_S(rng)
        Debug.Print "P90", .Percentile_Inc(rng, 0.9)
        Debug.Print "Count FL", .CountIf(Range("A2:A1000"), "FL")
        Debug.Print "SumIf FL", .SumIf(Range("A2:A1000"), "FL", rng)
        Debug.Print "SumIfs", .SumIfs(rng, Range("A2:A1000"), "FL", Range("B2:B1000"), "Wood")
    End With
End Sub

Sub CleanData()
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant: arr = ws.Range("A2:F" & lngLast).Value
    Dim r As Long, c As Long
    For r = 1 To UBound(arr, 1)
        For c = 1 To UBound(arr, 2)
            If VarType(arr(r, c)) = vbString Then
                arr(r, c) = Trim(arr(r, c))
                If arr(r, c) = "" Or UCase(arr(r, c)) = "N/A" Then arr(r, c) = Empty
            End If
        Next c
    Next r
    ws.Range("A2").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
End Sub

Sub DataQualityChecks()
    ' Count blanks, negatives, duplicates in exposure data
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant: arr = ws.Range("A2:D" & lngLast).Value
    Dim r As Long, lngBlank As Long, lngNeg As Long
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim lngDup As Long
    For r = 1 To UBound(arr, 1)
        If Trim(CStr(arr(r, 1))) = "" Then lngBlank = lngBlank + 1
        If Val(arr(r, 4)) < 0 Then lngNeg = lngNeg + 1
        If dict.Exists(CStr(arr(r, 1))) Then lngDup = lngDup + 1 Else dict.Add CStr(arr(r, 1)), 1
    Next r
    MsgBox "Rows: " & lngLast - 1 & vbCrLf & "Blank ID: " & lngBlank & _
           vbCrLf & "Negative TIV: " & lngNeg & vbCrLf & "Duplicate ID: " & lngDup, _
           vbInformation, "DQ Report"
End Sub

Sub ReconcileTwoSheets()
    ' Compare Current vs Previous by ID (col A), TIV col D. Flag differences.
    Dim wsCur As Worksheet, wsPrev As Worksheet
    Set wsCur = ThisWorkbook.Worksheets("Current")
    Set wsPrev = ThisWorkbook.Worksheets("Previous")
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim lngLast As Long, r As Long
    lngLast = wsPrev.Cells(wsPrev.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lngLast
        dict(CStr(wsPrev.Cells(r, 1).Value)) = Val(wsPrev.Cells(r, 4).Value)
    Next r
    lngLast = wsCur.Cells(wsCur.Rows.Count, 1).End(xlUp).Row
    wsCur.Range("E1").Value = "Prev TIV": wsCur.Range("F1").Value = "Change %"
    For r = 2 To lngLast
        Dim strID As String: strID = CStr(wsCur.Cells(r, 1).Value)
        If dict.Exists(strID) Then
            wsCur.Cells(r, 5).Value = dict(strID)
            If dict(strID) <> 0 Then
                wsCur.Cells(r, 6).Value = (Val(wsCur.Cells(r, 4).Value) - dict(strID)) / dict(strID)
                wsCur.Cells(r, 6).NumberFormat = "0.0%"
                If Abs(wsCur.Cells(r, 6).Value) > 0.1 Then _
                    wsCur.Cells(r, 6).Interior.Color = RGB(255, 199, 206)
            End If
        Else
            wsCur.Cells(r, 5).Value = "NEW"
        End If
    Next r
    MsgBox "Reconciliation done.", vbInformation
End Sub
