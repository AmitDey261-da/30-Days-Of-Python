Attribute VB_Name = "mod03_Loops_Conditions"
Option Explicit
'====================================================================
' 03_Loops_Conditions - If, Select Case, For, For Each, Do While/Until
'====================================================================

Sub IfElseDemo()
    Dim dblLossRatio As Double: dblLossRatio = 0.85
    If dblLossRatio > 1 Then
        MsgBox "Loss more than premium - danger"
    ElseIf dblLossRatio > 0.7 Then
        MsgBox "High loss ratio - check"
    Else
        MsgBox "Healthy loss ratio"
    End If
    ' IIf = short if in one line
    Debug.Print IIf(dblLossRatio > 0.7, "High", "OK")
End Sub

Sub SelectCaseDemo()
    Dim strState As String: strState = "FL"
    Select Case strState
        Case "FL", "TX", "LA": Debug.Print "Hurricane coast"
        Case "CA": Debug.Print "Earthquake"
        Case "OK", "KS": Debug.Print "Severe convective storm"
        Case Else: Debug.Print "Other state"
    End Select
    Dim dblScore As Double: dblScore = 78
    Select Case dblScore
        Case Is >= 90: Debug.Print "A"
        Case 75 To 89: Debug.Print "B"
        Case 60 To 74: Debug.Print "C"
        Case Else: Debug.Print "D"
    End Select
End Sub

Sub ForLoopDemo()
    Dim i As Long, dblSum As Double
    For i = 1 To 10
        dblSum = dblSum + i
    Next i
    Debug.Print "Sum 1..10", dblSum
    For i = 10 To 1 Step -2     ' backwards, step 2
        Debug.Print i
    Next i
    ' Loop rows example: highlight loss > premium
    Dim lngRow As Long
    For lngRow = 2 To 100
        If Cells(lngRow, 3).Value > Cells(lngRow, 2).Value Then
            Cells(lngRow, 3).Font.Color = vbRed
        End If
    Next lngRow
End Sub

Sub ForEachDemo()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        Debug.Print ws.Name, ws.UsedRange.Address
    Next ws
    Dim cell As Range
    For Each cell In Range("A1:A20")
        If cell.Value = "" Then cell.Value = "N/A"
    Next cell
End Sub

Sub DoLoopDemo()
    Dim i As Long: i = 1
    Do While i <= 5          ' check first, then run
        Debug.Print "While", i: i = i + 1
    Loop
    i = 1
    Do                       ' run first, check after
        Debug.Print "Until", i: i = i + 1
    Loop Until i > 5
    ' Exit loop early
    For i = 1 To 100
        If i = 7 Then Exit For
    Next i
    Debug.Print "Stopped at", i
End Sub

Sub NestedLoopMultiplicationTable()
    Dim r As Long, c As Long
    For r = 1 To 5
        For c = 1 To 5
            Cells(r, c).Value = r * c
        Next c
    Next r
End Sub
