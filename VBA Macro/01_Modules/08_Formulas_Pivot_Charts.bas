Attribute VB_Name = "mod08_Pivot_Charts"
Option Explicit
'====================================================================
' 08_Formulas_Pivot_Charts - write formulas, PivotTable, charts
'====================================================================

Sub WriteFormulas()
    Range("D2").Formula = "=B2*C2"
    Range("D2:D100").Formula = "=B2*C2"        ' relative refs adjust per row
    Range("E2").Formula = "=IF(B2=0,0,C2/B2)"  ' loss ratio safe divide
    Range("F2").FormulaR1C1 = "=RC[-2]*RC[-1]" ' R1C1 style
    ' Named range
    ThisWorkbook.Names.Add Name:="ExposureData", _
        RefersTo:=ActiveSheet.Range("A1").CurrentRegion
    ' Convert formulas to values
    Range("D2:D100").Value = Range("D2:D100").Value
End Sub

Sub CreatePivotTable()
    Dim wsData As Worksheet, wsPivot As Worksheet
    Set wsData = ThisWorkbook.Worksheets("Data")
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Pivot").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Set wsPivot = ThisWorkbook.Worksheets.Add
    wsPivot.Name = "Pivot"
    Dim pc As PivotCache, pt As PivotTable
    Set pc = ThisWorkbook.PivotCaches.Create( _
        SourceType:=xlDatabase, SourceData:=wsData.Range("A1").CurrentRegion)
    Set pt = pc.CreatePivotTable(TableDestination:=wsPivot.Range("A3"), _
        TableName:="ExposurePivot")
    With pt
        .PivotFields("State").Orientation = xlRowField
        .PivotFields("Occupancy").Orientation = xlColumnField
        .AddDataField .PivotFields("TIV"), "Total TIV", xlSum
        .AddDataField .PivotFields("Premium"), "Total Premium", xlSum
        .RowGrand = True: .ColumnGrand = True
        .TableStyle2 = "PivotStyleMedium9"
    End With
    wsPivot.Columns.AutoFit
End Sub

Sub RefreshAllPivots()
    Dim ws As Worksheet, pt As PivotTable
    For Each ws In ThisWorkbook.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws
    ThisWorkbook.RefreshAll   ' also external connections / queries
End Sub

Sub CreateColumnChart()
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim ch As ChartObject
    Set ch = ws.ChartObjects.Add(Left:=300, Top:=20, Width:=520, Height:=300)
    With ch.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=ws.Range("A1:B6")   ' category + values with header
        .HasTitle = True: .ChartTitle.Text = "Total TIV by State"
        .HasLegend = False
        .Axes(xlCategory).HasTitle = True: .Axes(xlCategory).AxisTitle.Text = "State"
        .Axes(xlValue).HasTitle = True: .Axes(xlValue).AxisTitle.Text = "TIV"
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(11, 61, 102)
        .SeriesCollection(1).HasDataLabels = True
    End With
End Sub

Sub CreateLinePieScatter()
    Dim ws As Worksheet: Set ws = ActiveSheet
    ' Line chart
    Dim ch1 As ChartObject
    Set ch1 = ws.ChartObjects.Add(300, 340, 520, 280)
    With ch1.Chart
        .ChartType = xlLineMarkers
        .SetSourceData ws.Range("A1:C13")
        .HasTitle = True: .ChartTitle.Text = "Monthly Premium vs Loss"
    End With
    ' Pie chart
    Dim ch2 As ChartObject
    Set ch2 = ws.ChartObjects.Add(840, 20, 380, 280)
    With ch2.Chart
        .ChartType = xlPie
        .SetSourceData ws.Range("A1:B6")
        .HasTitle = True: .ChartTitle.Text = "TIV Share"
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(1).DataLabels.ShowPercentage = True
    End With
    ' Scatter: TIV vs Loss
    Dim ch3 As ChartObject
    Set ch3 = ws.ChartObjects.Add(840, 340, 460, 280)
    With ch3.Chart
        .ChartType = xlXYScatter
        .SeriesCollection.NewSeries
        .SeriesCollection(1).XValues = ws.Range("B2:B100")
        .SeriesCollection(1).Values = ws.Range("C2:C100")
        .HasTitle = True: .ChartTitle.Text = "TIV vs Loss"
    End With
End Sub

Sub DeleteAllCharts()
    Dim ch As ChartObject
    For Each ch In ActiveSheet.ChartObjects
        ch.Delete
    Next ch
End Sub
