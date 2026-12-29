Attribute VB_Name = "modSampleProject"
Option Explicit
'====================================================================
' modSampleProject - engine for sample project UserForm
' Button select Excel/CSV -> load -> clean -> summary -> charts -> report
' Import this module. Create frmSampleProject (see its code file).
' Show form: Sub StartSampleProject(): frmSampleProject.Show: End Sub
'====================================================================

Public gstrSampleFile As String

Sub StartSampleProject()
    frmSampleProject.Show
End Sub

Function LoadFileToSheet(strPath As String) As Worksheet
    ' Supports .csv (parsed) and .xlsx/.xlsm (opened and copied)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Data")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add: ws.Name = "Data"
    End If
    ws.Cells.Clear
    If LCase(Right(strPath, 4)) = ".csv" Then
        Dim intFile As Integer: intFile = FreeFile
        Open strPath For Input As #intFile
        Dim strLine As String, arr As Variant
        Dim lngRow As Long: lngRow = 1
        Do While Not EOF(intFile)
            Line Input #intFile, strLine
            arr = Split(strLine, ",")
            Dim c As Long
            For c = LBound(arr) To UBound(arr)
                If IsNumeric(arr(c)) And lngRow > 1 Then
                    ws.Cells(lngRow, c + 1).Value = CDbl(arr(c))
                Else
                    ws.Cells(lngRow, c + 1).Value = Trim(arr(c))
                End If
            Next c
            lngRow = lngRow + 1
        Loop
        Close #intFile
    Else
        Dim wb As Workbook
        Set wb = Workbooks.Open(strPath, ReadOnly:=True)
        wb.Worksheets(1).UsedRange.Copy Destination:=ws.Range("A1")
        wb.Close SaveChanges:=False
    End If
    ws.Range("A1:F1").Font.Bold = True
    ws.Columns.AutoFit
    Set LoadFileToSheet = ws
End Function

Sub CleanSampleData(ws As Worksheet)
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant: arr = ws.Range("A2:F" & lngLast).Value
    Dim r As Long
    For r = 1 To UBound(arr, 1)
        arr(r, 2) = UCase(Trim(CStr(arr(r, 2))))       ' state upper
        arr(r, 3) = Application.WorksheetFunction.Proper(Trim(CStr(arr(r, 3))))
        If Val(arr(r, 4)) < 0 Then arr(r, 4) = 0       ' TIV negative -> 0
        If Val(arr(r, 5)) < 0 Then arr(r, 5) = 0
        If Val(arr(r, 6)) < 0 Then arr(r, 6) = 0
    Next r
    ws.Range("A2").Resize(UBound(arr, 1), 6).Value = arr
    ws.Range("A1:F" & lngLast).RemoveDuplicates Columns:=Array(1), Header:=xlYes
End Sub

Sub BuildSummaryAndCharts(ws As Worksheet)
    ' Summary by State using Dictionary, then column + pie + bar charts
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant: arr = ws.Range("A2:F" & lngLast).Value
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim r As Long, strState As String, agg As Variant
    For r = 1 To UBound(arr, 1)
        strState = CStr(arr(r, 2))
        If Not dict.Exists(strState) Then dict.Add strState, Array(0, 0, 0, 0)
        agg = dict(strState)
        agg(0) = agg(0) + 1: agg(1) = agg(1) + Val(arr(r, 4))
        agg(2) = agg(2) + Val(arr(r, 5)): agg(3) = agg(3) + Val(arr(r, 6))
        dict(strState) = agg
    Next r
    Dim wsS As Worksheet
    On Error Resume Next
    Set wsS = ThisWorkbook.Worksheets("Summary")
    On Error GoTo 0
    If wsS Is Nothing Then
        Set wsS = ThisWorkbook.Worksheets.Add: wsS.Name = "Summary"
    End If
    wsS.Cells.Clear
    Dim ch As ChartObject
    For Each ch In wsS.ChartObjects: ch.Delete: Next ch
    wsS.Range("A1:F1").Value = Array("State", "Locations", "Total TIV", _
                                     "Premium", "Loss", "Loss Ratio")
    wsS.Range("A1:F1").Font.Bold = True
    wsS.Range("A1:F1").Interior.Color = RGB(11, 61, 102)
    wsS.Range("A1:F1").Font.Color = vbWhite
    Dim k As Variant, lngRow As Long: lngRow = 2
    For Each k In dict.Keys
        agg = dict(k)
        wsS.Cells(lngRow, 1).Value = k
        wsS.Cells(lngRow, 2).Value = agg(0)
        wsS.Cells(lngRow, 3).Value = agg(1)
        wsS.Cells(lngRow, 4).Value = agg(2)
        wsS.Cells(lngRow, 5).Value = agg(3)
        If agg(2) <> 0 Then wsS.Cells(lngRow, 6).Value = agg(3) / agg(2)
        lngRow = lngRow + 1
    Next k
    wsS.Range("C2:E" & lngRow - 1).NumberFormat = "#,##0"
    wsS.Range("F2:F" & lngRow - 1).NumberFormat = "0.0%"
    ' Conditional formatting loss ratio > 70%
    wsS.Range("F2:F" & lngRow - 1).FormatConditions.Delete
    wsS.Range("F2:F" & lngRow - 1).FormatConditions.Add _
        Type:=xlCellValue, Operator:=xlGreaterThan, Formula1:="0.7"
    wsS.Range("F2:F" & lngRow - 1).FormatConditions(1).Interior.Color = RGB(255, 199, 206)
    wsS.Columns.AutoFit
    ' Charts
    Dim ch1 As ChartObject
    Set ch1 = wsS.ChartObjects.Add(Left:=20, Top:=180, Width:=520, Height:=300)
    With ch1.Chart
        .ChartType = xlColumnClustered
        .SetSourceData wsS.Range("A1:C" & lngRow - 1)
        .HasTitle = True: .ChartTitle.Text = "Total TIV by State"
        .HasLegend = False
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(11, 61, 102)
        .SeriesCollection(1).HasDataLabels = True
    End With
    Dim ch2 As ChartObject
    Set ch2 = wsS.ChartObjects.Add(Left:=560, Top:=180, Width:=380, Height:=300)
    With ch2.Chart
        .ChartType = xlPie
        .SetSourceData wsS.Range("A1:A" & lngRow - 1 & ",C1:C" & lngRow - 1)
        .HasTitle = True: .ChartTitle.Text = "TIV Share by State"
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(1).DataLabels.ShowPercentage = True
    End With
    wsS.Activate
End Sub

Sub ExportSummaryPdf()
    Dim strPath As String
    strPath = ThisWorkbook.Path & "\Exposure_Summary_" & Format(Date, "yyyymmdd") & ".pdf"
    ThisWorkbook.Worksheets("Summary").ExportAsFixedFormat _
        Type:=xlTypePDF, Filename:=strPath
    MsgBox "PDF exported:" & vbCrLf & strPath, vbInformation
End Sub
