Attribute VB_Name = "modProjectsBeginner"
Option Explicit

' Beginner PROJECTS - 25 projects, each fully commented.
' HOW TO RUN: Alt+F11 import this file, Alt+F8 choose a P### macro, Run.
' SAFETY: Creates its own demo sheets. No real files deleted, no real email sent.


' Helper: return a sheet, creating it if missing. WHY: every project is self-contained.
Private Function B_Sheet(ByVal strName As String) As Worksheet
    On Error Resume Next
    Set B_Sheet = ThisWorkbook.Worksheets(strName)   ' Try to get existing sheet
    On Error GoTo 0
    If B_Sheet Is Nothing Then                        ' Nothing means not found
        Set B_Sheet = ThisWorkbook.Worksheets.Add     ' Create a new sheet
        B_Sheet.Name = strName                        ' Give it our name
    End If
End Function

' Helper: write sample employee/sales data. WHY: projects need data to practise on.
Private Sub B_Sample(ByVal ws As Worksheet)
    Dim arr As Variant, r As Long
    ws.Cells.Clear                                    ' Start clean every run
    arr = Array("Name,City,Sales,Marks", "Amit,Mumbai,120000,88", "Priya,Delhi,95000,76", _
                "Rahul,Mumbai,150000,92", "Sneha,Pune,80000,64", "Amit,Mumbai,120000,88")
    For r = LBound(arr) To UBound(arr)                ' Loop each CSV-like line
        ws.Cells(r + 1, 1).Value = Split(arr(r), ",")(0) ' Split by comma, take field 1
        ws.Cells(r + 1, 2).Value = Split(arr(r), ",")(1)
        ws.Cells(r + 1, 3).Value = Val(Split(arr(r), ",")(2))
        ws.Cells(r + 1, 4).Value = Val(Split(arr(r), ",")(3))
    Next r
End Sub


' ==========================================================================
' PROJECT P001: Hello Message Box
' LEVEL: Beginner
' WHAT IT DOES: Shows a welcome message box.
' WHY USEFUL: First macro every beginner writes; used for alerts in office tools.
' HOW IT WORKS:
'   Step 1: MsgBox shows text
'   Step 2: vbInformation adds icon
'   Step 3: Title is 3rd argument
' ==========================================================================

Public Sub P001_HelloMessageBox()
    ' MsgBox = message box. WHY: tell user something happened.
    MsgBox "Hello Amit! Welcome to VBA projects.", vbInformation, "P001 Hello"
End Sub

' ==========================================================================
' PROJECT P002: Simple Calculator
' LEVEL: Beginner
' WHAT IT DOES: Adds, subtracts, multiplies, divides two numbers from InputBox.
' WHY USEFUL: Basic arithmetic automation; interview favourite.
' HOW IT WORKS:
'   Step 1: InputBox asks user
'   Step 2: Val converts text to number
'   Step 3: Check divide by zero
' ==========================================================================

Public Sub P002_SimpleCalculator()
    Dim dblA As Double, dblB As Double
    dblA = Val(InputBox("Enter first number", "Calculator"))   ' Val: text -> number
    dblB = Val(InputBox("Enter second number", "Calculator"))
    If dblB = 0 Then MsgBox "Cannot divide by zero", vbExclamation: Exit Sub
    MsgBox "Add=" & dblA + dblB & vbCrLf & "Subtract=" & dblA - dblB & vbCrLf & _
           "Multiply=" & dblA * dblB & vbCrLf & "Divide=" & Round(dblA / dblB, 2)
End Sub

' ==========================================================================
' PROJECT P003: Grade Checker
' LEVEL: Beginner
' WHAT IT DOES: Gives grade A/B/C/F from marks.
' WHY USEFUL: If-ElseIf logic used in HR, school, performance rating.
' HOW IT WORKS:
'   Step 1: Read marks
'   Step 2: Compare ranges top to bottom
'   Step 3: Show grade
' ==========================================================================

Public Sub P003_GradeChecker()
    Dim lngMarks As Long, strGrade As String
    lngMarks = Val(InputBox("Enter marks 0-100"))
    If lngMarks >= 90 Then strGrade = "A"          ' Highest check first
    ElseIf lngMarks >= 75 Then strGrade = "B"
    ElseIf lngMarks >= 60 Then strGrade = "C"
    ElseIf lngMarks >= 40 Then strGrade = "D"
    Else: strGrade = "F (Fail)"
    End If
    MsgBox "Marks " & lngMarks & " = Grade " & strGrade
End Sub

' ==========================================================================
' PROJECT P004: EMI Calculator
' LEVEL: Beginner
' WHAT IT DOES: Calculates monthly loan EMI.
' WHY USEFUL: Banking interview + real loan planning.
' HOW IT WORKS:
'   Step 1: Formula EMI=P*r*(1+r)^n/((1+r)^n-1)
'   Step 2: Monthly rate = annual/12/100
' ==========================================================================

Public Sub P004_EMICalculator()
    Dim dblP As Double, dblR As Double, lngN As Long, dblEMI As Double
    dblP = 500000: dblR = 9 / 12 / 100: lngN = 60  ' Principal, monthly rate, months
    dblEMI = dblP * dblR * (1 + dblR) ^ lngN / ((1 + dblR) ^ lngN - 1) ' ^ means power
    MsgBox "Loan Rs " & Format(dblP, "#,##0") & " EMI = Rs " & Format(dblEMI, "#,##0.00")
End Sub

' ==========================================================================
' PROJECT P005: Temperature Converter
' LEVEL: Beginner
' WHAT IT DOES: Celsius to Fahrenheit and back.
' WHY USEFUL: Function writing practice.
' HOW IT WORKS:
'   Step 1: Function returns value
'   Step 2: Call it twice
' ==========================================================================

Public Function P005_CelsiusToFahrenheit(ByVal dblC As Double) As Double
    P005_CelsiusToFahrenheit = dblC * 9 / 5 + 32   ' Return by assigning to function name
End Function
Public Sub P005_RunTemperature()
    MsgBox "30C = " & P005_CelsiusToFahrenheit(30) & "F"  ' Reuse function anywhere
End Sub

' ==========================================================================
' PROJECT P006: Format Header Row
' LEVEL: Beginner
' WHAT IT DOES: Makes header bold, coloured, centred.
' WHY USEFUL: Every report needs clean header.
' HOW IT WORKS:
'   Step 1: Create sample data
'   Step 2: Format range A1:D1
'   Step 3: AutoFit columns
' ==========================================================================

Public Sub P006_FormatHeader()
    Dim ws As Worksheet: Set ws = B_Sheet("P006_Format"): B_Sample ws
    With ws.Range("A1:D1")                          ' With: many settings, one object
        .Font.Bold = True: .Font.Color = vbWhite
        .Interior.Color = RGB(31, 78, 120)          ' Dark blue background
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns("A:D").AutoFit                       ' Width fits content
End Sub

' ==========================================================================
' PROJECT P007: Auto Serial Number
' LEVEL: Beginner
' WHAT IT DOES: Adds 1,2,3... in column A.
' WHY USEFUL: Lists, invoices, trackers.
' HOW IT WORKS:
'   Step 1: Loop rows
'   Step 2: Write counter
' ==========================================================================

Public Sub P007_AutoSerialNumber()
    Dim ws As Worksheet, r As Long: Set ws = B_Sheet("P007_Serial"): B_Sample ws
    ws.Columns(1).Insert                            ' Make space for S.No
    ws.Cells(1, 1).Value = "S.No"
    For r = 2 To 6: ws.Cells(r, 1).Value = r - 1: Next r ' r-1 gives 1..5
End Sub

' ==========================================================================
' PROJECT P008: Highlight Duplicates
' LEVEL: Beginner
' WHAT IT DOES: Colours duplicate names yellow.
' WHY USEFUL: Data quality check in CAT exposure data.
' HOW IT WORKS:
'   Step 1: Dictionary remembers seen names
'   Step 2: Second time = duplicate
' ==========================================================================

Public Sub P008_HighlightDuplicates()
    Dim ws As Worksheet, r As Long, dict As Object
    Set ws = B_Sheet("P008_Dup"): B_Sample ws
    Set dict = CreateObject("Scripting.Dictionary") ' Late binding, no reference needed
    For r = 2 To 6
        If dict.Exists(ws.Cells(r, 1).Value) Then   ' Seen before?
            ws.Cells(r, 1).Interior.Color = vbYellow
        Else
            dict.Add ws.Cells(r, 1).Value, 1        ' Remember first time
        End If
    Next r
End Sub

' ==========================================================================
' PROJECT P009: Remove Blank Rows
' LEVEL: Beginner
' WHAT IT DOES: Deletes rows where column A is empty.
' WHY USEFUL: Cleaning client data before analysis.
' HOW IT WORKS:
'   Step 1: Loop bottom to top
'   Step 2: Delete blank row
' ==========================================================================

Public Sub P009_RemoveBlankRows()
    Dim ws As Worksheet, r As Long: Set ws = B_Sheet("P009_Blank"): B_Sample ws
    ws.Rows(4).ClearContents                        ' Create a blank row to demo
    For r = 10 To 2 Step -1                         ' Bottom-up: deleting shifts rows up
        If Trim(ws.Cells(r, 1).Value) = "" Then ws.Rows(r).Delete
    Next r
    MsgBox "Blank rows removed"
End Sub

' ==========================================================================
' PROJECT P010: Copy Sheet
' LEVEL: Beginner
' WHAT IT DOES: Copies active sheet with date name.
' WHY USEFUL: Backup before changing data.
' HOW IT WORKS:
'   Step 1: Copy sheet
'   Step 2: Rename with date
' ==========================================================================

Public Sub P010_CopySheet()
    Dim ws As Worksheet: Set ws = B_Sheet("P010_Data"): B_Sample ws
    ws.Copy After:=ws                               ' Duplicate sheet after itself
    ActiveSheet.Name = "Backup_" & Format(Date, "yyyymmdd") ' Date in name = version
End Sub

' ==========================================================================
' PROJECT P011: Protect Sheet
' LEVEL: Beginner
' WHAT IT DOES: Protects sheet, unlocks input cells.
' WHY USEFUL: Stop users breaking formulas.
' HOW IT WORKS:
'   Step 1: Unlock input range
'   Step 2: Protect sheet
' ==========================================================================

Public Sub P011_ProtectSheet()
    Dim ws As Worksheet: Set ws = B_Sheet("P011_Protect"): B_Sample ws
    ws.Range("C2:C6").Locked = False                ' These cells stay editable
    ws.Protect Password:="", UserInterfaceOnly:=True ' Macros can still edit
    MsgBox "Sheet protected. Only Sales column editable. Unprotect: Review tab."
End Sub

' ==========================================================================
' PROJECT P012: Print Settings
' LEVEL: Beginner
' WHAT IT DOES: Sets landscape, fit to page, titles.
' WHY USEFUL: Professional report printing.
' HOW IT WORKS:
'   Step 1: PageSetup properties
'   Step 2: Print titles repeat
' ==========================================================================

Public Sub P012_PrintSettings()
    Dim ws As Worksheet: Set ws = B_Sheet("P012_Print"): B_Sample ws
    With ws.PageSetup
        .Orientation = xlLandscape: .PaperSize = xlPaperA4
        .FitToPage = True: .FitToWidth = 1: .FitToHeight = 0 ' Fit width, any height
    End With
    ws.PrintTitleRows = "1:1"                       ' Header repeats every page
End Sub

' ==========================================================================
' PROJECT P013: Date Difference
' LEVEL: Beginner
' WHAT IT DOES: Days between two dates.
' WHY USEFUL: Ageing, SLA, deadline tracking.
' HOW IT WORKS:
'   Step 1: DateDiff function
'   Step 2: Show days/months
' ==========================================================================

Public Sub P013_DateDifference()
    Dim dtStart As Date: dtStart = DateSerial(2026, 1, 1)
    MsgBox "Days from 1-Jan-2026 to today: " & DateDiff("d", dtStart, Date) & _
           vbCrLf & "Months: " & DateDiff("m", dtStart, Date) ' "d"=days "m"=months
End Sub

' ==========================================================================
' PROJECT P014: Age Calculator
' LEVEL: Beginner
' WHAT IT DOES: Exact age in years from birth date.
' WHY USEFUL: HR/KYC forms.
' HOW IT WORKS:
'   Step 1: DateDiff years
'   Step 2: Adjust if birthday not yet
' ==========================================================================

Public Sub P014_AgeCalculator()
    Dim dtDOB As Date, lngAge As Long
    dtDOB = DateSerial(1995, 6, 15)
    lngAge = DateDiff("yyyy", dtDOB, Date)
    If DateSerial(Year(Date), Month(dtDOB), Day(dtDOB)) > Date Then lngAge = lngAge - 1
    MsgBox "Age = " & lngAge & " years"             ' Correction if birthday pending
End Sub

' ==========================================================================
' PROJECT P015: Currency Format
' LEVEL: Beginner
' WHAT IT DOES: Formats numbers as Indian Rupees.
' WHY USEFUL: Finance reports.
' HOW IT WORKS:
'   Step 1: NumberFormat string
'   Step 2: Apply to range
' ==========================================================================

Public Sub P015_CurrencyFormat()
    Dim ws As Worksheet: Set ws = B_Sheet("P015_Currency"): B_Sample ws
    ws.Range("C2:C6").NumberFormat = """Rs"" #,##0.00" ' Display only, value unchanged
End Sub

' ==========================================================================
' PROJECT P016: Find And Replace
' LEVEL: Beginner
' WHAT IT DOES: Replaces Mumbai with Bombay in sheet.
' WHY USEFUL: Bulk correction.
' HOW IT WORKS:
'   Step 1: Range.Replace
'   Step 2: MatchCase False
' ==========================================================================

Public Sub P016_FindReplace()
    Dim ws As Worksheet: Set ws = B_Sheet("P016_Replace"): B_Sample ws
    ws.Cells.Replace What:="Mumbai", Replacement:="Bombay", MatchCase:=False
    MsgBox "Replaced all Mumbai -> Bombay"
End Sub

' ==========================================================================
' PROJECT P017: Sort Data
' LEVEL: Beginner
' WHAT IT DOES: Sorts by Sales descending.
' WHY USEFUL: Ranking top performers/losses.
' HOW IT WORKS:
'   Step 1: Sort object
'   Step 2: Key + order
' ==========================================================================

Public Sub P017_SortData()
    Dim ws As Worksheet: Set ws = B_Sheet("P017_Sort"): B_Sample ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("C1"), Order1:=xlDescending, Header:=xlYes
End Sub

' ==========================================================================
' PROJECT P018: Filter Data
' LEVEL: Beginner
' WHAT IT DOES: AutoFilter city = Mumbai.
' WHY USEFUL: Quick subset view.
' HOW IT WORKS:
'   Step 1: AutoFilter
'   Step 2: Field=column number
' ==========================================================================

Public Sub P018_FilterData()
    Dim ws As Worksheet: Set ws = B_Sheet("P018_Filter"): B_Sample ws
    ws.Range("A1:D6").AutoFilter Field:=2, Criteria1:="Mumbai" ' Field 2 = City
End Sub

' ==========================================================================
' PROJECT P019: Sum By Colour
' LEVEL: Beginner
' WHAT IT DOES: Sums cells with yellow fill.
' WHY USEFUL: Colour-coded manual marking totals.
' HOW IT WORKS:
'   Step 1: Loop cells
'   Step 2: Check Interior.Color
' ==========================================================================

Public Sub P019_SumByColour()
    Dim ws As Worksheet, c As Range, dblSum As Double
    Set ws = B_Sheet("P019_Colour"): B_Sample ws
    ws.Range("C2").Interior.Color = vbYellow: ws.Range("C4").Interior.Color = vbYellow
    For Each c In ws.Range("C2:C6")                 ' For Each visits every cell
        If c.Interior.Color = vbYellow Then dblSum = dblSum + c.Value
    Next c
    MsgBox "Yellow total = " & dblSum
End Sub

' ==========================================================================
' PROJECT P020: Count Words
' LEVEL: Beginner
' WHAT IT DOES: Counts words in a sentence.
' WHY USEFUL: Text analysis basics.
' HOW IT WORKS:
'   Step 1: Split by space
'   Step 2: UBound+1
' ==========================================================================

Public Sub P020_CountWords()
    Dim strText As String: strText = "Catastrophe modelling needs clean exposure data"
    MsgBox "Words = " & UBound(Split(Trim(strText), " ")) + 1 ' Split makes array
End Sub

' ==========================================================================
' PROJECT P021: Password Generator
' LEVEL: Beginner
' WHAT IT DOES: Random 10-character password.
' WHY USEFUL: Security utility; Rnd practice.
' HOW IT WORKS:
'   Step 1: Character pool
'   Step 2: Random pick loop
' ==========================================================================

Public Sub P021_PasswordGenerator()
    Dim strPool As String, strPwd As String, i As Long
    strPool = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789@#$"
    Randomize                                       ' New random seed each run
    For i = 1 To 10
        strPwd = strPwd & Mid(strPool, Int(Rnd * Len(strPool)) + 1, 1)
    Next i
    MsgBox "Password: " & strPwd
End Sub

' ==========================================================================
' PROJECT P022: Random Sample Names
' LEVEL: Beginner
' WHAT IT DOES: Picks random winner from list.
' WHY USEFUL: Lucky draw, audit sampling.
' HOW IT WORKS:
'   Step 1: Array of names
'   Step 2: Rnd index
' ==========================================================================

Public Sub P022_RandomWinner()
    Dim arr As Variant: arr = Array("Amit", "Priya", "Rahul", "Sneha", "Kiran")
    Randomize
    MsgBox "Winner: " & arr(Int(Rnd * (UBound(arr) + 1))) ' Index 0..4
End Sub

' ==========================================================================
' PROJECT P023: Invoice Total
' LEVEL: Beginner
' WHAT IT DOES: Qty x Price + GST invoice.
' WHY USEFUL: Billing automation.
' HOW IT WORKS:
'   Step 1: Write items
'   Step 2: Formula total
'   Step 3: GST 18%
' ==========================================================================

Public Sub P023_InvoiceTotal()
    Dim ws As Worksheet: Set ws = B_Sheet("P023_Invoice"): ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("Item", "Qty", "Price", "Amount")
    ws.Range("A2").Value = "Laptop": ws.Range("B2").Value = 2: ws.Range("C2").Value = 50000
    ws.Range("A3").Value = "Mouse": ws.Range("B3").Value = 5: ws.Range("C3").Value = 800
    ws.Range("D2").Formula = "=B2*C2": ws.Range("D3").Formula = "=B3*C3"
    ws.Range("C5").Value = "Subtotal": ws.Range("D5").Formula = "=SUM(D2:D3)"
    ws.Range("C6").Value = "GST 18%": ws.Range("D6").Formula = "=D5*18%"
    ws.Range("C7").Value = "Grand Total": ws.Range("D7").Formula = "=D5+D6"
    ws.Range("D2:D7").NumberFormat = "#,##0.00"
End Sub

' ==========================================================================
' PROJECT P024: Attendance Counter
' LEVEL: Beginner
' WHAT IT DOES: Counts Present/Absent with COUNTIF.
' WHY USEFUL: HR daily report.
' HOW IT WORKS:
'   Step 1: COUNTIF formula in VBA
'   Step 2: Show result
' ==========================================================================

Public Sub P024_AttendanceCounter()
    Dim ws As Worksheet: Set ws = B_Sheet("P024_Attendance"): ws.Cells.Clear
    ws.Range("A1:A6").Value = Application.Transpose(Array("Status", "P", "P", "A", "P", "A"))
    MsgBox "Present=" & Application.CountIf(ws.Range("A2:A6"), "P") & _
           " Absent=" & Application.CountIf(ws.Range("A2:A6"), "A")
End Sub

' ==========================================================================
' PROJECT P025: Birthday Reminder Pattern
' LEVEL: Beginner
' WHAT IT DOES: Lists birthdays in next 7 days.
' WHY USEFUL: CRM/HR reminder; pattern only, no email sent.
' HOW IT WORKS:
'   Step 1: Compare month/day
'   Step 2: Collect names
' ==========================================================================

Public Sub P025_BirthdayReminder()
    Dim ws As Worksheet, r As Long, strMsg As String
    Set ws = B_Sheet("P025_Birthday"): ws.Cells.Clear
    ws.Range("A1:B1").Value = Array("Name", "DOB")
    ws.Range("A2").Value = "Amit": ws.Range("B2").Value = Date + 3 ' Demo: 3 days later
    ws.Range("A3").Value = "Priya": ws.Range("B3").Value = Date + 40
    For r = 2 To 3
        If ws.Cells(r, 2).Value - Date >= 0 And ws.Cells(r, 2).Value - Date <= 7 Then
            strMsg = strMsg & ws.Cells(r, 1).Value & vbCrLf
        End If
    Next r
    MsgBox "Birthdays in 7 days:" & vbCrLf & IIf(strMsg = "", "None", strMsg)
End Sub
