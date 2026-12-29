Attribute VB_Name = "mod02_Ranges_Cells"
Option Explicit
'====================================================================
' 02_Ranges_Cells - Range, Cells, Offset, Resize, Union, Intersect,
' UsedRange, CurrentRegion, last row/column (VERY important)
'====================================================================

Sub RangeBasics()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("Sheet1")
    ws.Range("A1").Value = "Name"                 ' A1 notation
    ws.Range("A2:B2").Value = Array("Amit", "Mumbai")
    ws.Cells(3, 1).Value = "Row3 Col1"            ' Cells(row, column)
    ws.Cells(3, 2).Value = 87000
    Debug.Print ws.Range("A1").Value
    Debug.Print ws.Range("A1:B3").Address         ' $A$1:$B$3
    ws.Range("A1").Font.Bold = True
    ws.Range("A1:B1").Interior.Color = RGB(220, 235, 247)
End Sub

Function LastRow(ws As Worksheet, Optional lngCol As Long = 1) As Long
    ' Most professional way: go to bottom, come up (Ctrl+Up)
    LastRow = ws.Cells(ws.Rows.Count, lngCol).End(xlUp).Row
End Function

Function LastColumn(ws As Worksheet, Optional lngRow As Long = 1) As Long
    LastColumn = ws.Cells(lngRow, ws.Columns.Count).End(xlToLeft).Column
End Function

Sub OffsetResize()
    Dim rng As Range: Set rng = Range("B2")
    rng.Offset(1, 0).Value = "One row down"       ' Offset(rows, cols)
    rng.Offset(0, 1).Value = "One col right"
    rng.Offset(-1, -1).Value = "A1 from B2"
    Range("A5").Resize(3, 2).Value = "Block"      ' Resize(rows, cols) 3x2 block
    ' CurrentRegion = table around a cell (like Ctrl+A on table)
    Debug.Print Range("A1").CurrentRegion.Address
    ' UsedRange = all used cells on sheet (can include formatting-only cells)
    Debug.Print ActiveSheet.UsedRange.Address
End Sub

Sub UnionIntersect()
    Dim rngU As Range, rngI As Range
    Set rngU = Union(Range("A1:A5"), Range("C1:C5"))       ' combine areas
    rngU.Interior.Color = vbYellow
    Set rngI = Intersect(Range("A1:C5"), Range("B2:D4"))   ' overlap only
    If Not rngI Is Nothing Then rngI.Font.Bold = True
End Sub

Sub SpecialCellsDemo()
    ' Find blanks, formulas, constants, visible cells only (after filter)
    On Error Resume Next
    Range("A1:Z100").SpecialCells(xlCellTypeBlanks).Value = 0
    Range("A1:Z100").SpecialCells(xlCellTypeFormulas).Font.Color = vbBlue
    Range("A1:Z100").SpecialCells(xlCellTypeVisible).Copy Destination:=Range("AA1")
    On Error GoTo 0
End Sub

Sub CopyPasteValues()
    ' Professional: copy values directly, avoid clipboard when possible
    Dim ws As Worksheet: Set ws = ActiveSheet
    ws.Range("A1:B10").Copy Destination:=ws.Range("D1")     ' copy all
    ws.Range("F1:G10").Value = ws.Range("A1:B10").Value     ' values only, faster
    ws.Range("A1:B10").Copy
    ws.Range("I1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
End Sub

Sub FindAndReplaceDemo()
    Dim rngFound As Range
    Set rngFound = Cells.Find(What:="Amit", LookIn:=xlValues, LookAt:=xlWhole)
    If Not rngFound Is Nothing Then
        MsgBox "Found at " & rngFound.Address & " row " & rngFound.Row
    Else
        MsgBox "Not found"
    End If
    Cells.Replace What:="Mumbai", Replacement:="Mumbai, India", LookAt:=xlPart
End Sub

Sub LoopThroughRange()
    Dim cell As Range, dblTotal As Double
    For Each cell In Range("B2:B100")
        If IsNumeric(cell.Value) Then dblTotal = dblTotal + cell.Value
    Next cell
    MsgBox "Total = " & Format(dblTotal, "#,##0")
End Sub
