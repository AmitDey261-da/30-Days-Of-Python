Attribute VB_Name = "mod07_Formatting"
Option Explicit
'====================================================================
' 07_Formatting_Conditional - fonts, fills, borders, number formats,
' conditional formatting, data validation, freeze panes, filters
'====================================================================

Sub FormatHeader()
    Dim rng As Range: Set rng = Range("A1:F1")
    With rng
        .Font.Name = "Calibri": .Font.Size = 11: .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(11, 61, 102)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    Rows(1).RowHeight = 22
    Columns("A:F").AutoFit
End Sub

Sub NumberFormats()
    Range("A2").NumberFormat = "#,##0"              ' 1,250,000
    Range("B2").NumberFormat = "#,##0.00"
    Range("C2").NumberFormat = "0.0%"               ' 85.6%
    Range("D2").NumberFormat = "dd-mmm-yyyy"
    Range("E2").NumberFormat = """Rs."" #,##0"      ' Rs. 87,000
    Range("F2").NumberFormat = "@"                  ' text
End Sub

Sub ConditionalFormattingDemo()
    Dim rng As Range: Set rng = Range("C2:C1000")
    rng.FormatConditions.Delete
    ' Highlight loss ratio > 100%
    rng.FormatConditions.Add Type:=xlCellValue, Operator:=xlGreaterThan, Formula1:="1"
    rng.FormatConditions(1).Interior.Color = RGB(255, 199, 206)
    rng.FormatConditions(1).Font.Color = RGB(156, 0, 6)
    ' Colour scale
    Dim cs As ColorScale
    Set cs = Range("D2:D1000").FormatConditions.AddColorScale(ColorScaleType:=3)
    ' Data bars / icon sets also available: AddDatabar, AddIconSetCondition
    ' Formula rule: highlight whole row if state = FL
    Dim fc As FormatCondition
    Set fc = Range("A2:F1000").FormatConditions.Add( _
        Type:=xlExpression, Formula1:="=$A2=""FL""")
    fc.Interior.Color = RGB(255, 242, 204)
End Sub

Sub DataValidationDemo()
    With Range("A2:A100").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="FL,TX,LA,CA,OK"
        .ErrorTitle = "Wrong state": .ErrorMessage = "Please select a valid state."
        .InputTitle = "State": .InputMessage = "Select state code"
    End With
End Sub

Sub FreezeFilterPrintTitles()
    ActiveSheet.Range("A2").Select
    ActiveWindow.FreezePanes = True          ' freeze header row
    If Not ActiveSheet.AutoFilterMode Then
        ActiveSheet.Range("A1").CurrentRegion.AutoFilter
    End If
    ActiveSheet.PageSetup.PrintTitleRows = "1:1"
End Sub

Sub BandedRows()
    Dim lngLast As Long, r As Long
    lngLast = Cells(Rows.Count, 1).End(xlUp).Row
    For r = 2 To lngLast
        If r Mod 2 = 0 Then
            Range(Cells(r, 1), Cells(r, 6)).Interior.Color = RGB(242, 242, 242)
        End If
    Next r
End Sub
