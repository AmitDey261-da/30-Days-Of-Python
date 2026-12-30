Attribute VB_Name = "mod15_Syntax_Demos"
Option Explicit
'=====================================================================
' 15_Syntax_Demos.bas
' Runnable demos for EVERY VBA syntax element.
' How to use: import into Excel (Alt+F11 > File > Import File),
' click inside any Demo Sub, press F5, watch Immediate Window (Ctrl+G).
' Each demo comments WHAT the syntax is, WHY use it, WHEN use it.
'=====================================================================

'--- Module-level declarations ---------------------------------------
' Private = only this module sees it. Public = whole workbook sees it.
Private m_strModuleNote As String
Public g_strLastDemo As String

' Const = value that never changes. One place to edit magic numbers.
Private Const SHEET_DEMO As String = "SyntaxDemo"
Private Const HURRICANE_FACTOR As Double = 1.5

' Enum = named numbers. StatusApproved reads better than 2.
Public Enum PolicyStatus
    StatusPending = 1
    StatusApproved = 2
    StatusRejected = 3
End Enum

' Type = group related fields into one record variable.
Public Type ExposureRecord
    PolicyId As String
    State As String
    TIV As Double
    Premium As Double
End Type

'=====================================================================
' DEMO 1: Dim, data types, assignment, Debug.Print
' Dim declares a variable. Debug.Print writes to Immediate Window.
'=====================================================================
Public Sub Demo01_Dim_And_DebugPrint()
    Dim strState As String          ' text
    Dim lngPolicyCount As Long      ' whole number (Long, not Integer!)
    Dim dblTIV As Double            ' decimal
    Dim curPremium As Currency      ' exact money
    Dim blnIsFlorida As Boolean     ' True/False
    Dim dtRunDate As Date           ' date

    strState = "Florida"
    lngPolicyCount = 15234
    dblTIV = 1250000.75
    curPremium = 12500.5
    blnIsFlorida = (strState = "Florida")
    dtRunDate = Date                ' Date function = today

    ' Debug.Print: WHAT = trace output, WHY = debug without popups,
    ' WHEN = development. & joins text. Comma = tab zones.
    Debug.Print "State=" & strState & " Count=" & lngPolicyCount
    Debug.Print "TIV", dblTIV, "Premium", curPremium
    Debug.Print "IsFlorida=" & blnIsFlorida & " RunDate=" & Format(dtRunDate, "yyyy-mm-dd")
    g_strLastDemo = "Demo01"
End Sub

'=====================================================================
' DEMO 2: Sub vs Function, ByVal vs ByRef, Optional, ParamArray
' Sub = action, no return. Function = returns a value.
'=====================================================================
Public Sub Demo02_Sub_Function_Args()
    Dim lngCounter As Long
    lngCounter = 10

    IncrementByRef lngCounter       ' ByRef: caller's variable changes
    Debug.Print "After ByRef: " & lngCounter        ' 11

    IncrementByVal lngCounter       ' ByVal: copy only, no change here
    Debug.Print "After ByVal: " & lngCounter        ' still 11

    Debug.Print "LossRatio=" & LossRatio(800000, 1000000)   ' 0.8
    Debug.Print "LossRatio named=" & LossRatio(dblPremium:=1000000, dblLosses:=800000)
    ShowReport                      ' Optional argument omitted -> "ALL"
    ShowReport "Florida"            ' Optional argument given
    Debug.Print "Total=" & TotalPremium(100, 200, 300, 400) ' ParamArray
End Sub

Private Sub IncrementByRef(ByRef lngValue As Long)
    lngValue = lngValue + 1
End Sub

Private Sub IncrementByVal(ByVal lngValue As Long)
    lngValue = lngValue + 1         ' changes only the copy
End Sub

Public Function LossRatio(ByVal dblLosses As Double, _
                          ByVal dblPremium As Double) As Double
    ' Assign result to function name = return value.
    If dblPremium = 0 Then
        LossRatio = 0
    Else
        LossRatio = dblLosses / dblPremium
    End If
End Function

Private Sub ShowReport(Optional ByVal strState As String = "ALL")
    Debug.Print "Report for state: " & strState
End Sub

Private Function TotalPremium(ParamArray amounts() As Variant) As Double
    Dim i As Long, dblTotal As Double
    For i = LBound(amounts) To UBound(amounts)
        dblTotal = dblTotal + CDbl(amounts(i))
    Next i
    TotalPremium = dblTotal
End Function

'=====================================================================
' DEMO 3: If/ElseIf/Else, Select Case, IIf warning
'=====================================================================
Public Sub Demo03_Conditions()
    Dim dblLR As Double, strFlag As String, strState As String
    dblLR = 0.92
    strState = "Florida"

    If dblLR > 1 Then
        strFlag = "Loss making"
    ElseIf dblLR > 0.8 Then
        strFlag = "Watch"
    Else
        strFlag = "Healthy"
    End If
    Debug.Print "Flag=" & strFlag

    ' Select Case: one value, many possibilities. Cleaner than ElseIf chain.
    Dim dblFactor As Double
    Select Case strState
        Case "Florida", "Texas", "Louisiana"
            dblFactor = HURRICANE_FACTOR
        Case "California"
            dblFactor = 1.3
        Case Else
            dblFactor = 1#
    End Select
    Debug.Print "Factor=" & dblFactor

    ' IIf = inline choice. WARNING: both sides always evaluate in VBA.
    Debug.Print "IIf=" & IIf(dblLR > 1, "Bad", "OK")
End Sub

'=====================================================================
' DEMO 4: For Next Step, For Each, Do While, Exit For
'=====================================================================
Public Sub Demo04_Loops()
    Dim lngRow As Long
    For lngRow = 1 To 5
        Debug.Print "Row " & lngRow
    Next lngRow

    For lngRow = 5 To 1 Step -1     ' backwards: safe pattern for deleting rows
        Debug.Print "Backwards " & lngRow
    Next lngRow

    Dim ws As Worksheet             ' For Each: every item in a collection
    For Each ws In ThisWorkbook.Worksheets
        Debug.Print "Sheet: " & ws.Name
    Next ws

    Dim lngTry As Long              ' Do While: unknown count, condition first
    lngTry = 0
    Do While lngTry < 3
        lngTry = lngTry + 1
        Debug.Print "Attempt " & lngTry
    Loop

    For lngRow = 1 To 100           ' Exit For: leave loop early when found
        If lngRow = 4 Then
            Debug.Print "Found at " & lngRow
            Exit For
        End If
    Next lngRow
End Sub

'=====================================================================
' DEMO 5: Arrays, ReDim Preserve, LBound/UBound, Split/Join
'=====================================================================
Public Sub Demo05_Arrays()
    Dim arrStates() As String       ' dynamic array, no size yet
    Dim lngN As Long
    lngN = 0

    Dim varItem As Variant
    For Each varItem In Array("Florida", "Texas", "California")
        lngN = lngN + 1
        ReDim Preserve arrStates(1 To lngN)  ' grow, KEEP old values
        arrStates(lngN) = CStr(varItem)
    Next varItem

    Dim i As Long
    For i = LBound(arrStates) To UBound(arrStates)
        Debug.Print i, arrStates(i)
    Next i
    Debug.Print "Joined=" & Join(arrStates, ", ")

    Dim arrParts() As String
    arrParts = Split("POL-FL-001", "-")      ' text -> array, 0-based
    Debug.Print "Parts: " & arrParts(0) & " | " & arrParts(1) & " | " & arrParts(2)

    Erase arrStates                 ' free memory
End Sub

'=====================================================================
' DEMO 6: Set, objects, With End With, Nothing, Is
' Objects need Set. With = shortcut for repeated reference.
'=====================================================================
Public Sub Demo06_Objects_With()
    Dim ws As Worksheet
    On Error Resume Next            ' small known-risk line only
    Set ws = ThisWorkbook.Worksheets(SHEET_DEMO)
    On Error GoTo 0                 ' restore normal error behaviour
    If ws Is Nothing Then           ' Is + Nothing = object does not exist
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = SHEET_DEMO
    End If

    With ws.Range("A1")             ' leading dot = of the With object
        .Value = "State"
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 120)
        .Font.Color = vbWhite
    End With
    ws.Range("A2").Value = "Florida"
    ws.Range("B1").Value = "TIV"
    ws.Range("B2").Value = 1250000
    ws.Columns("A:B").AutoFit
    Debug.Print "Wrote demo data to sheet " & ws.Name

    Set ws = Nothing                ' release reference
End Sub

'=====================================================================
' DEMO 7: String functions (cleaning client data)
'=====================================================================
Public Sub Demo07_Strings()
    Dim strRaw As String
    strRaw = "  florida  "
    Debug.Print "Trim/UCase: [" & UCase(Trim(strRaw)) & "]"
    Debug.Print "Len=" & Len("Florida") & " Left=" & Left("Florida", 2) & _
                " Right=" & Right("POL-2026", 4) & " Mid=" & Mid("POL-FL-001", 5, 2)
    Debug.Print "InStr=" & InStr(1, "Florida", "rid") & _
                " Replace=" & Replace("1,250,000", ",", "")
    Debug.Print "Proper=" & StrConv("florida", vbProperCase)
    Debug.Print "Format money=" & Format(1250000, "#,##0") & _
                " Percent=" & FormatPercent(0.8)
    Debug.Print "Like test=" & ("POL-1234" Like "POL-####")
End Sub

'=====================================================================
' DEMO 8: Math, conversion, checking functions
'=====================================================================
Public Sub Demo08_Math_Convert_Check()
    Debug.Print "Abs=" & Abs(-500) & " Int=" & Int(7.9) & " Fix=" & Fix(-7.9)
    Debug.Print "Round banker: 2.5->" & Round(2.5, 0) & " 3.5->" & Round(3.5, 0)
    Debug.Print "Worksheet Round half-up: 2.5->" & _
                Application.WorksheetFunction.Round(2.5, 0)
    Debug.Print "Mod even check 10 Mod 2=" & (10 Mod 2) & " 7\\2=" & (7 \ 2)
    Debug.Print "CDbl=" & CDbl("1250.75") & " Val=" & Val("1250abc") & _
                " CStr=" & CStr(2026)
    Debug.Print "IsNumeric=" & IsNumeric("123") & " IsDate=" & IsDate("30-Dec-2026")
    Dim varEmpty As Variant
    Debug.Print "IsEmpty=" & IsEmpty(varEmpty) & " TypeName=" & TypeName(1.5)
End Sub

'=====================================================================
' DEMO 9: Date functions
'=====================================================================
Public Sub Demo09_Dates()
    Dim dtToday As Date, dtMonthEnd As Date
    dtToday = Date
    dtMonthEnd = DateSerial(Year(dtToday), Month(dtToday) + 1, 0) ' last day
    Debug.Print "Today=" & Format(dtToday, "yyyy-mm-dd") & _
                " MonthEnd=" & Format(dtMonthEnd, "yyyy-mm-dd")
    Debug.Print "Add 3 months=" & Format(DateAdd("m", 3, dtToday), "yyyy-mm-dd")
    Debug.Print "Days to year end=" & DateDiff("d", dtToday, DateSerial(Year(dtToday), 12, 31))
    Debug.Print "Month name=" & MonthName(Month(dtToday)) & _
                " Weekday=" & Weekday(dtToday) & " (1=Sun)"
End Sub

'=====================================================================
' DEMO 10: Financial functions (banking)
'=====================================================================
Public Sub Demo10_Financial()
    Dim dblEMI As Double
    ' Loan 500000, 9% yearly, 5 years. Pmt sign: money out negative.
    dblEMI = -Pmt(0.09 / 12, 5 * 12, 500000)
    Debug.Print "Monthly EMI=" & Format(dblEMI, "#,##0.00")
    Debug.Print "FV of 10000 monthly 10y 12%=" & _
                Format(-FV(0.12 / 12, 120, 10000), "#,##0")
    Debug.Print "PV of 100000 in 5y at 8%=" & _
                Format(-PV(0.08, 5, 0, 100000), "#,##0")
End Sub

'=====================================================================
' DEMO 11: Error handling pattern (memorise this skeleton)
'=====================================================================
Public Sub Demo11_ErrorHandling()
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Dim dblResult As Double
    dblResult = 100 / 0             ' deliberate error 11 for demo
    Debug.Print dblResult

CleanExit:
    Application.ScreenUpdating = True   ' always restore, even on error
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Demo11"
    Resume CleanExit                ' jump to cleanup, do not retry bad line
End Sub

'=====================================================================
' DEMO 12: File write/read with Open, Print #, Line Input #, Close
' Print # writes to file. Debug.Print writes to Immediate Window.
'=====================================================================
Public Sub Demo12_File_Print_Input()
    Dim strPath As String, intFile As Integer, strLine As String
    strPath = Environ("TEMP") & "\vba_syntax_demo.txt"

    intFile = FreeFile              ' next free channel number
    Open strPath For Output As #intFile   ' create/overwrite
    Print #intFile, "State,TIV"           ' Print # = write line to file
    Print #intFile, "Florida,1250000"
    Write #intFile, "Texas", 980000       ' Write # adds quotes around text
    Close #intFile                        ' flush + release. Never forget.

    intFile = FreeFile
    Open strPath For Input As #intFile    ' read mode
    Do While Not EOF(intFile)             ' EOF = end of file?
        Line Input #intFile, strLine      ' read one whole line
        Debug.Print "File line: " & strLine
    Loop
    Close #intFile

    Debug.Print "File exists=" & (Len(Dir(strPath)) > 0) & _
                " Size=" & FileLen(strPath)
    Kill strPath                    ' delete file (no Recycle Bin - careful!)
End Sub

'=====================================================================
' DEMO 13: Dictionary + Collection (CreateObject late binding)
'=====================================================================
Public Sub Demo13_Dictionary_Collection()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict("Florida") = 1250000
    dict("Texas") = 980000
    Debug.Print "Exists Florida=" & dict.Exists("Florida") & _
                " TIV=" & dict("Florida") & " Count=" & dict.Count

    Dim varKey As Variant
    For Each varKey In dict.Keys
        Debug.Print varKey, dict(varKey)
    Next varKey

    Dim col As Collection
    Set col = New Collection        ' New = create instance
    col.Add "Florida", "FL"         ' value, key
    col.Add "Texas", "TX"
    Debug.Print "Collection FL=" & col("FL") & " Count=" & col.Count

    Set dict = Nothing
    Set col = Nothing
End Sub

'=====================================================================
' DEMO 14: Type, Enum, Static, Choose/Switch
'=====================================================================
Public Sub Demo14_Type_Enum_Static()
    Dim rec As ExposureRecord
    rec.PolicyId = "POL-FL-001"
    rec.State = "Florida"
    rec.TIV = 2500000
    rec.Premium = 31000
    Debug.Print rec.PolicyId, rec.State, rec.TIV, _
                "LR factor band=" & Choose(2, "Low", "Medium", "High")

    Dim enStatus As PolicyStatus
    enStatus = StatusApproved
    Debug.Print "Status value=" & enStatus & " (named number)"

    Debug.Print "CallCount=" & CallCounter() & " again=" & CallCounter()
End Sub

Private Function CallCounter() As Long
    Static lngCount As Long         ' Static remembers between calls
    lngCount = lngCount + 1
    CallCounter = lngCount
End Function

'=====================================================================
' DEMO 15: MsgBox / InputBox interaction
'=====================================================================
Public Sub Demo15_MsgBox_InputBox()
    Dim strState As String
    strState = InputBox("Enter state name:", "Filter", "Florida")
    If Len(strState) = 0 Then       ' Cancel or empty
        Debug.Print "User cancelled"
        Exit Sub
    End If
    If MsgBox("Run report for " & strState & "?", _
              vbYesNo + vbQuestion, "Confirm") = vbYes Then
        MsgBox "Report started for " & strState, vbInformation, "Demo15"
    Else
        Debug.Print "User said No"
    End If
End Sub
