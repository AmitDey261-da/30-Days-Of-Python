Attribute VB_Name = "modBlackRockDQ"
Option Explicit

' Flag missing price / negative market value in a holdings sheet.
' Assumes: A=Portfolio B=Security C=Sector D=MarketValue E=Price, header row 1.
' Syntax-checked by inspection only; test in Excel on a copy first.
Public Sub FlagHoldingsBreaks()
    Dim ws As Worksheet, lastRow As Long, r As Long, breaks As Long
    Set ws = ThisWorkbook.Worksheets("Holdings")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Application.ScreenUpdating = False
    On Error GoTo CleanFail
    For r = 2 To lastRow
        ws.Rows(r).Interior.ColorIndex = xlNone
        If Len(Trim$(CStr(ws.Cells(r, 5).Value))) = 0 _
           Or Val(ws.Cells(r, 4).Value) < 0 Then
            ws.Rows(r).Interior.Color = RGB(255, 199, 206)
            breaks = breaks + 1
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBox "Breaks flagged: " & breaks, vbInformation
    Exit Sub
CleanFail:
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
End Sub
