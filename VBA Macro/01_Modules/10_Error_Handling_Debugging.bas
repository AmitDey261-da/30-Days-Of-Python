Attribute VB_Name = "mod10_Error_Handling"
Option Explicit
'====================================================================
' 10_Error_Handling_Debugging - professional error handling pattern
' Debug: F8 step, F9 breakpoint, Ctrl+G Immediate, Locals, Watch
'====================================================================

Sub ProfessionalPattern()
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    ' ===== main work here =====
    Dim dblResult As Double
    dblResult = 100 / 4
    MsgBox "Result " & dblResult
CleanExit:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Error"
    ' LogError Err.Number, Err.Description, "ProfessionalPattern"
    Resume CleanExit
End Sub

Sub ErrorTypes()
    ' On Error Resume Next: ignore error, check Err.Number after
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("NoSuchSheet")
    If Err.Number <> 0 Then
        Debug.Print "Sheet missing:", Err.Description
        Err.Clear
    End If
    On Error GoTo 0   ' back to normal (stop on error)
    ' Raise your own error:
    ' Err.Raise vbObjectError + 1000, "MyMacro", "Premium cannot be negative"
End Sub

Function SafeDivide(dblA As Double, dblB As Double) As Double
    If dblB = 0 Then SafeDivide = 0 Else SafeDivide = dblA / dblB
End Function

Sub LogError(lngNum As Long, strDesc As String, strProc As String)
    Dim strPath As String: strPath = ThisWorkbook.Path & "\error_log.txt"
    Dim intFile As Integer: intFile = FreeFile
    Open strPath For Append As #intFile
    Print #intFile, Format(Now, "yyyy-mm-dd hh:nn:ss"), strProc, lngNum, strDesc
    Close #intFile
End Sub

Sub DebuggingTools()
    Debug.Print "Value check:", Range("A1").Value
    Debug.Assert Range("A1").Value <> ""   ' stops if False in IDE
    ' Stop   ' uncomment to pause code here like breakpoint
    Dim i As Long
    For i = 1 To 3
        Debug.Print "Loop", i   ' watch in Immediate Window Ctrl+G
    Next i
End Sub

' Common errors:
' 9  Subscript out of range -> sheet/array index wrong
' 13 Type mismatch -> text in number variable
' 91 Object variable not set -> forgot Set
' 1004 Application-defined error -> range/sheet problem, protected sheet
' 424 Object required
' 438 Object doesn't support property/method -> wrong object type
