Attribute VB_Name = "modProjectsIntermediate"
Option Explicit

' Intermediate PROJECTS - 25 projects, each fully commented.
' HOW TO RUN: Alt+F11 import this file, Alt+F8 choose a P### macro, Run.
' SAFETY: Creates its own demo sheets. No real files deleted, no real email sent.


' Helper: return a sheet, creating it if missing. WHY: every project is self-contained.
Private Function I_Sheet(ByVal strName As String) As Worksheet
    On Error Resume Next
    Set I_Sheet = ThisWorkbook.Worksheets(strName)   ' Try to get existing sheet
    On Error GoTo 0
    If I_Sheet Is Nothing Then                        ' Nothing means not found
        Set I_Sheet = ThisWorkbook.Worksheets.Add     ' Create a new sheet
        I_Sheet.Name = strName                        ' Give it our name
    End If
End Function

' Helper: write sample employee/sales data. WHY: projects need data to practise on.
Private Sub I_Sample(ByVal ws As Worksheet)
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
' PROJECT P026: Reconcile Two Sheets
' LEVEL: Intermediate
' WHAT IT DOES: Compares IDs in Sheet A vs B, lists missing.
' WHY USEFUL: Core CAT/banking reconciliation skill.
' HOW IT WORKS:
'   Step 1: Dictionary of B IDs
'   Step 2: Loop A, flag missing
' ==========================================================================

Public Sub P026_ReconcileTwoSheets()
    Dim wsA As Worksheet, wsB As Worksheet, dict As Object, r As Long, strMiss As String
    Set wsA = I_Sheet("P026_A"): Set wsB = I_Sheet("P026_B")
    wsA.Range("A1:A5").Value = Application.Transpose(Array("ID", 101, 102, 103, 104))
    wsB.Range("A1:A4").Value = Application.Transpose(Array("ID", 101, 102, 104))
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To 4: dict(CStr(wsB.Cells(r, 1).Value)) = 1: Next r ' Remember B IDs
    For r = 2 To 5
        If Not dict.Exists(CStr(wsA.Cells(r, 1).Value)) Then strMiss = strMiss & wsA.Cells(r, 1).Value & " "
    Next r
    MsgBox "In A but missing in B: " & strMiss      ' Answer: 103
End Sub

' ==========================================================================
' PROJECT P027: Data Quality Checker
' LEVEL: Intermediate
' WHAT IT DOES: Counts missing, duplicates, negative values.
' WHY USEFUL: Exposure DQ report Amit does daily.
' HOW IT WORKS:
'   Step 1: Loop data
'   Step 2: Count each issue
' ==========================================================================

Public Sub P027_DataQualityChecker()
    Dim ws As Worksheet, r As Long, lngMiss As Long, lngNeg As Long
    Set ws = I_Sheet("P027_DQ"): I_Sample ws: ws.Range("C3").ClearContents
    For r = 2 To 6
        If ws.Cells(r, 3).Value = "" Then lngMiss = lngMiss + 1
        If Val(ws.Cells(r, 3).Value) < 0 Then lngNeg = lngNeg + 1
    Next r
    MsgBox "Missing Sales=" & lngMiss & " Negative=" & lngNeg
End Sub

' ==========================================================================
' PROJECT P028: Summary By Category
' LEVEL: Intermediate
' WHAT IT DOES: Total sales per city using Dictionary.
' WHY USEFUL: GroupBy in VBA, like Pandas groupby.
' HOW IT WORKS:
'   Step 1: Dictionary key=city
'   Step 2: Add sales
' ==========================================================================

Public Sub P028_SummaryByCity()
    Dim ws As Worksheet, dict As Object, r As Long, k As Variant, strOut As String
    Set ws = I_Sheet("P028_Summary"): I_Sample ws
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To 6
        dict(ws.Cells(r, 2).Value) = dict(ws.Cells(r, 2).Value) + ws.Cells(r, 3).Value
    Next r
    For Each k In dict.Keys: strOut = strOut & k & " = " & dict(k) & vbCrLf: Next k
    MsgBox strOut
End Sub

' ==========================================================================
' PROJECT P029: Pivot Table Creator
' LEVEL: Intermediate
' WHAT IT DOES: Creates PivotTable city vs sales.
' WHY USEFUL: Management summary in one click.
' HOW IT WORKS:
'   Step 1: PivotCache from range
'   Step 2: Add fields
' ==========================================================================

Public Sub P029_CreatePivot()
    Dim ws As Worksheet, wsP As Worksheet, pc As PivotCache, pt As PivotTable
    Set ws = I_Sheet("P029_Data"): I_Sample ws: Set wsP = I_Sheet("P029_Pivot"): wsP.Cells.Clear
    Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:D6"))
    Set pt = pc.CreatePivotTable(wsP.Range("A1"), "SalesPivot")
    pt.PivotFields("City").Orientation = xlRowField
    pt.AddDataField pt.PivotFields("Sales"), "Total Sales", xlSum
End Sub

' ==========================================================================
' PROJECT P030: Chart Creator
' LEVEL: Intermediate
' WHAT IT DOES: Column chart sales by name.
' WHY USEFUL: Visual report automation.
' HOW IT WORKS:
'   Step 1: ChartObjects.Add
'   Step 2: Set source + title
' ==========================================================================

Public Sub P030_CreateChart()
    Dim ws As Worksheet, ch As ChartObject
    Set ws = I_Sheet("P030_Chart"): I_Sample ws
    Set ch = ws.ChartObjects.Add(Left:=300, Top:=20, Width:=420, Height:=260)
    ch.Chart.ChartType = xlColumnClustered
    ch.Chart.SetSourceData ws.Range("A1:A6,C1:C6")  ' Names + Sales
    ch.Chart.HasTitle = True: ch.Chart.ChartTitle.Text = "Sales by Person"
End Sub

' ==========================================================================
' PROJECT P031: Dashboard KPI
' LEVEL: Intermediate
' WHAT IT DOES: KPI boxes total, average, max with formatting.
' WHY USEFUL: Dashboard front page.
' HOW IT WORKS:
'   Step 1: Calculate KPIs
'   Step 2: Format big boxes
' ==========================================================================

Public Sub P031_DashboardKPI()
    Dim ws As Worksheet, wsD As Worksheet
    Set ws = I_Sheet("P031_Data"): I_Sample ws: Set wsD = I_Sheet("P031_Dashboard"): wsD.Cells.Clear
    wsD.Range("A1").Value = "TOTAL SALES": wsD.Range("A2").Value = Application.Sum(ws.Range("C2:C6"))
    wsD.Range("C1").Value = "AVERAGE": wsD.Range("C2").Value = Application.Average(ws.Range("C2:C6"))
    wsD.Range("E1").Value = "MAX": wsD.Range("E2").Value = Application.Max(ws.Range("C2:C6"))
    wsD.Range("A1:F2").Font.Size = 16: wsD.Range("A1:F1").Font.Bold = True
    wsD.Columns("A:F").AutoFit
End Sub

' ==========================================================================
' PROJECT P032: CSV Import Export
' LEVEL: Intermediate
' WHAT IT DOES: Writes CSV file and reads it back.
' WHY USEFUL: Data exchange with other systems.
' HOW IT WORKS:
'   Step 1: Open For Output
'   Step 2: Print # lines
'   Step 3: Read Line Input
' ==========================================================================

Public Sub P032_CSVImportExport()
    Dim strPath As String, lngFile As Long, strLine As String
    strPath = ThisWorkbook.Path & "\demo_export.csv"
    lngFile = FreeFile
    Open strPath For Output As #lngFile             ' Create/overwrite file
    Print #lngFile, "Name,City,Sales"               ' Print # writes a line
    Print #lngFile, "Amit,Mumbai,120000"
    Close #lngFile
    lngFile = FreeFile: Open strPath For Input As #lngFile
    Do While Not EOF(lngFile)                       ' EOF = end of file
        Line Input #lngFile, strLine: Debug.Print strLine
    Loop
    Close #lngFile: MsgBox "CSV written and read: " & strPath
End Sub

' ==========================================================================
' PROJECT P033: Split Workbook By Value
' LEVEL: Intermediate
' WHAT IT DOES: One sheet per city from data.
' WHY USEFUL: Sending city-wise files to teams.
' HOW IT WORKS:
'   Step 1: Unique cities Dictionary
'   Step 2: Copy rows
' ==========================================================================

Public Sub P033_SplitByCity()
    Dim ws As Worksheet, dict As Object, r As Long, k As Variant, wsOut As Worksheet, lngRow As Long
    Set ws = I_Sheet("P033_Data"): I_Sample ws
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To 6: dict(ws.Cells(r, 2).Value) = 1: Next r
    For Each k In dict.Keys
        Set wsOut = I_Sheet("City_" & k): wsOut.Cells.Clear: lngRow = 1
        ws.Rows(1).Copy wsOut.Rows(1)
        For r = 2 To 6
            If ws.Cells(r, 2).Value = k Then lngRow = lngRow + 1: ws.Rows(r).Copy wsOut.Rows(lngRow)
        Next r
    Next k
    MsgBox "Sheets created per city"
End Sub

' ==========================================================================
' PROJECT P034: Merge Sheets
' LEVEL: Intermediate
' WHAT IT DOES: Combines demo sheets into one.
' WHY USEFUL: Monthly branch files consolidation.
' HOW IT WORKS:
'   Step 1: Loop sheets
'   Step 2: Copy used range
' ==========================================================================

Public Sub P034_MergeSheets()
    Dim ws As Worksheet, wsOut As Worksheet, lngNext As Long, lngLast As Long
    Set wsOut = I_Sheet("P034_Merged"): wsOut.Cells.Clear: lngNext = 1
    For Each ws In ThisWorkbook.Worksheets
        If Left(ws.Name, 5) = "City_" Then          ' Only split sheets from P033
            lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            ws.Range("A2:D" & lngLast).Copy wsOut.Cells(lngNext, 1)
            lngNext = lngNext + lngLast - 1
        End If
    Next ws
    MsgBox "Merged rows: " & lngNext - 1
End Sub

' ==========================================================================
' PROJECT P035: Outlook Email Pattern
' LEVEL: Intermediate
' WHAT IT DOES: Creates draft email, does NOT send.
' WHY USEFUL: Report distribution pattern, safe demo.
' HOW IT WORKS:
'   Step 1: CreateObject Outlook
'   Step 2: Display draft only
' ==========================================================================

Public Sub P035_OutlookDraftPattern()
    Dim olApp As Object, olMail As Object
    On Error GoTo NoOutlook
    Set olApp = CreateObject("Outlook.Application") ' Late binding
    Set olMail = olApp.CreateItem(0)                ' 0 = mail item
    olMail.Subject = "Daily Exposure Report"
    olMail.Body = "Hello team," & vbCrLf & "Please find today's report attached."
    olMail.Display                                  ' SHOW draft only, never .Send in demo
    Exit Sub
NoOutlook: MsgBox "Outlook not available on this PC"
End Sub

' ==========================================================================
' PROJECT P036: PDF Export
' LEVEL: Intermediate
' WHAT IT DOES: Exports sheet to PDF.
' WHY USEFUL: Client report delivery.
' HOW IT WORKS:
'   Step 1: ExportAsFixedFormat
'   Step 2: xlTypePDF
' ==========================================================================

Public Sub P036_ExportPDF()
    Dim ws As Worksheet: Set ws = I_Sheet("P036_Report"): I_Sample ws
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ThisWorkbook.Path & "\P036_Report.pdf"
    MsgBox "PDF saved next to workbook"
End Sub

' ==========================================================================
' PROJECT P037: Folder File Lister
' LEVEL: Intermediate
' WHAT IT DOES: Lists files in workbook folder.
' WHY USEFUL: Audit which files received.
' HOW IT WORKS:
'   Step 1: Dir function loop
'   Step 2: Write names
' ==========================================================================

Public Sub P037_ListFiles()
    Dim ws As Worksheet, strFile As String, r As Long
    Set ws = I_Sheet("P037_Files"): ws.Cells.Clear: r = 1
    strFile = Dir(ThisWorkbook.Path & "\*.*")       ' First file
    Do While strFile <> ""
        r = r + 1: ws.Cells(r, 1).Value = strFile
        strFile = Dir                               ' Next file, no argument
    Loop
End Sub

' ==========================================================================
' PROJECT P038: Rename Files Pattern
' LEVEL: Intermediate
' WHAT IT DOES: Shows rename plan, does not rename.
' WHY USEFUL: Bulk rename safely with preview first.
' HOW IT WORKS:
'   Step 1: Build old->new list
'   Step 2: Name statement explained
' ==========================================================================

Public Sub P038_RenamePattern()
    ' PATTERN ONLY: preview first, rename after checking. Real rename line:
    ' Name oldPath As newPath   ' WHY commented: avoid accidental rename in demo
    Dim arr As Variant, i As Long, strMsg As String
    arr = Array("report1.xlsx", "report2.xlsx")
    For i = LBound(arr) To UBound(arr)
        strMsg = strMsg & arr(i) & " -> 2026_" & arr(i) & vbCrLf
    Next i
    MsgBox "Rename preview:" & vbCrLf & strMsg
End Sub

' ==========================================================================
' PROJECT P039: Data Validation Builder
' LEVEL: Intermediate
' WHAT IT DOES: Dropdown list in cells.
' WHY USEFUL: Stop wrong data entry.
' HOW IT WORKS:
'   Step 1: Validation.Add list
'   Step 2: Error alert
' ==========================================================================

Public Sub P039_ValidationDropdown()
    Dim ws As Worksheet: Set ws = I_Sheet("P039_Validation"): ws.Cells.Clear
    ws.Range("A1").Value = "Choose City"
    With ws.Range("B1").Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="Mumbai,Delhi,Pune,Bengaluru"
        .ShowError = True
    End With
End Sub

' ==========================================================================
' PROJECT P040: Conditional Formatting Rules
' LEVEL: Intermediate
' WHAT IT DOES: Red fill sales below 90000, green above 120000.
' WHY USEFUL: Traffic-light reports.
' HOW IT WORKS:
'   Step 1: FormatConditions.Add
'   Step 2: CellValue rules
' ==========================================================================

Public Sub P040_ConditionalFormatting()
    Dim ws As Worksheet: Set ws = I_Sheet("P040_CF"): I_Sample ws
    ws.Range("C2:C6").FormatConditions.Delete
    With ws.Range("C2:C6").FormatConditions.Add(xlCellValue, xlLess, "90000")
        .Interior.Color = RGB(255, 199, 206)
    End With
    With ws.Range("C2:C6").FormatConditions.Add(xlCellValue, xlGreater, "120000")
        .Interior.Color = RGB(198, 239, 206)
    End With
End Sub

' ==========================================================================
' PROJECT P041: Lookup Helper XLOOKUP Style
' LEVEL: Intermediate
' WHAT IT DOES: Find sales by name with INDEX/MATCH logic.
' WHY USEFUL: Lookup without VLOOKUP limits.
' HOW IT WORKS:
'   Step 1: Match finds row
'   Step 2: Index returns value
' ==========================================================================

Public Sub P041_LookupHelper()
    Dim ws As Worksheet, varRow As Variant
    Set ws = I_Sheet("P041_Lookup"): I_Sample ws
    varRow = Application.Match("Rahul", ws.Range("A2:A6"), 0) ' Position in list
    If IsError(varRow) Then MsgBox "Not found" Else MsgBox "Rahul Sales=" & ws.Cells(varRow + 1, 3).Value
End Sub

' ==========================================================================
' PROJECT P042: VLOOKUP Replacement Dictionary
' LEVEL: Intermediate
' WHAT IT DOES: Fast lookup for 100k rows using Dictionary.
' WHY USEFUL: Performance: Dictionary beats VLOOKUP loop.
' HOW IT WORKS:
'   Step 1: Load Dictionary once
'   Step 2: Lookup instant
' ==========================================================================

Public Sub P042_DictionaryLookup()
    Dim ws As Worksheet, dict As Object, r As Long
    Set ws = I_Sheet("P042_Lookup"): I_Sample ws
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To 6: dict(ws.Cells(r, 1).Value) = ws.Cells(r, 3).Value: Next r
    MsgBox "Priya Sales=" & dict("Priya")            ' Direct key access, very fast
End Sub

' ==========================================================================
' PROJECT P043: Text Cleaner
' LEVEL: Intermediate
' WHAT IT DOES: Trim, proper case, remove extra spaces.
' WHY USEFUL: Cleaning client names/addresses.
' HOW IT WORKS:
'   Step 1: Trim + WorksheetFunction.Proper
'   Step 2: Clean non-printable
' ==========================================================================

Public Sub P043_TextCleaner()
    Dim ws As Worksheet, r As Long
    Set ws = I_Sheet("P043_Clean"): I_Sample ws
    ws.Range("A2").Value = "  aMIT   dey "
    For r = 2 To 6
        ws.Cells(r, 1).Value = Application.Proper(Application.Trim(ws.Cells(r, 1).Value))
    Next r
End Sub

' ==========================================================================
' PROJECT P044: Advanced Duplicate Remover
' LEVEL: Intermediate
' WHAT IT DOES: RemoveDuplicates on Name+City.
' WHY USEFUL: Exact duplicate cleaning.
' HOW IT WORKS:
'   Step 1: Range.RemoveDuplicates
'   Step 2: Columns array
' ==========================================================================

Public Sub P044_RemoveDuplicates()
    Dim ws As Worksheet: Set ws = I_Sheet("P044_Dedup"): I_Sample ws
    ws.Range("A1:D6").RemoveDuplicates Columns:=Array(1, 2, 3, 4), Header:=xlYes
    MsgBox "Exact duplicates removed"
End Sub

' ==========================================================================
' PROJECT P045: Transpose Data
' LEVEL: Intermediate
' WHAT IT DOES: Rows become columns.
' WHY USEFUL: Reshape for reports.
' HOW IT WORKS:
'   Step 1: Copy PasteSpecial Transpose
' ==========================================================================

Public Sub P045_Transpose()
    Dim ws As Worksheet: Set ws = I_Sheet("P045_Transpose"): I_Sample ws
    ws.Range("A1:D6").Copy
    ws.Range("A8").PasteSpecial Paste:=xlPasteValues, Transpose:=True
    Application.CutCopyMode = False
End Sub

' ==========================================================================
' PROJECT P046: Unpivot Data
' LEVEL: Intermediate
' WHAT IT DOES: Wide months to long rows.
' WHY USEFUL: Power BI/database ready format.
' HOW IT WORKS:
'   Step 1: Nested loop
'   Step 2: Write long table
' ==========================================================================

Public Sub P046_Unpivot()
    Dim ws As Worksheet, wsOut As Worksheet, r As Long, c As Long, lngOut As Long
    Set ws = I_Sheet("P046_Wide"): ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("Name", "Jan", "Feb", "Mar")
    ws.Range("A2").Value = "Amit": ws.Range("B2").Value = 10: ws.Range("C2").Value = 20: ws.Range("D2").Value = 30
    ws.Range("A3").Value = "Priya": ws.Range("B3").Value = 15: ws.Range("C3").Value = 25: ws.Range("D3").Value = 35
    Set wsOut = I_Sheet("P046_Long"): wsOut.Cells.Clear
    wsOut.Range("A1:C1").Value = Array("Name", "Month", "Value"): lngOut = 1
    For r = 2 To 3
        For c = 2 To 4
            lngOut = lngOut + 1
            wsOut.Cells(lngOut, 1).Value = ws.Cells(r, 1).Value
            wsOut.Cells(lngOut, 2).Value = ws.Cells(1, c).Value
            wsOut.Cells(lngOut, 3).Value = ws.Cells(r, c).Value
        Next c
    Next r
End Sub

' ==========================================================================
' PROJECT P047: Calendar Generator
' LEVEL: Intermediate
' WHAT IT DOES: Month calendar grid.
' WHY USEFUL: Planning, leave tracker.
' HOW IT WORKS:
'   Step 1: First day weekday
'   Step 2: Fill grid
' ==========================================================================

Public Sub P047_Calendar()
    Dim ws As Worksheet, dtFirst As Date, lngDay As Long, lngCol As Long, lngRow As Long
    Set ws = I_Sheet("P047_Calendar"): ws.Cells.Clear
    dtFirst = DateSerial(Year(Date), Month(Date), 1)
    ws.Range("A1").Value = Format(dtFirst, "mmmm yyyy")
    ws.Range("A2:G2").Value = Array("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat")
    lngCol = Weekday(dtFirst): lngRow = 3
    For lngDay = 1 To Day(DateSerial(Year(Date), Month(Date) + 1, 0))
        ws.Cells(lngRow, lngCol).Value = lngDay
        lngCol = lngCol + 1: If lngCol > 7 Then lngCol = 1: lngRow = lngRow + 1
    Next lngDay
End Sub

' ==========================================================================
' PROJECT P048: Loan Amortisation Schedule
' LEVEL: Intermediate
' WHAT IT DOES: Month-wise principal/interest/balance.
' WHY USEFUL: Banking core project.
' HOW IT WORKS:
'   Step 1: EMI formula
'   Step 2: Interest=balance*rate
'   Step 3: Principal=EMI-interest
' ==========================================================================

Public Sub P048_LoanSchedule()
    Dim ws As Worksheet, dblBal As Double, dblR As Double, dblEMI As Double, m As Long
    Dim dblInt As Double, dblPrin As Double
    Set ws = I_Sheet("P048_Loan"): ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("Month", "EMI", "Interest", "Principal", "Balance")
    dblBal = 500000: dblR = 9 / 12 / 100
    dblEMI = dblBal * dblR * (1 + dblR) ^ 60 / ((1 + dblR) ^ 60 - 1)
    For m = 1 To 60
        dblInt = dblBal * dblR: dblPrin = dblEMI - dblInt: dblBal = dblBal - dblPrin
        ws.Cells(m + 1, 1).Value = m: ws.Cells(m + 1, 2).Value = Round(dblEMI, 2)
        ws.Cells(m + 1, 3).Value = Round(dblInt, 2): ws.Cells(m + 1, 4).Value = Round(dblPrin, 2)
        ws.Cells(m + 1, 5).Value = Round(dblBal, 2)
    Next m
End Sub

' ==========================================================================
' PROJECT P049: SIP Calculator
' LEVEL: Intermediate
' WHAT IT DOES: Future value of monthly SIP.
' WHY USEFUL: Wealth planning.
' HOW IT WORKS:
'   Step 1: FV formula
'   Step 2: Monthly compounding
' ==========================================================================

Public Sub P049_SIPCalculator()
    Dim dblMonthly As Double, dblR As Double, lngN As Long, dblFV As Double
    dblMonthly = 10000: dblR = 12 / 12 / 100: lngN = 120 ' 10k, 12%, 10 years
    dblFV = dblMonthly * (((1 + dblR) ^ lngN - 1) / dblR) * (1 + dblR)
    MsgBox "Invested Rs " & Format(dblMonthly * lngN, "#,##0") & _
           " Value Rs " & Format(dblFV, "#,##0")
End Sub

' ==========================================================================
' PROJECT P050: Exposure Summary And Loss Ratio
' LEVEL: Intermediate
' WHAT IT DOES: TIV by state + loss ratio.
' WHY USEFUL: Direct CAT modelling work.
' HOW IT WORKS:
'   Step 1: Dictionary TIV by state
'   Step 2: Loss ratio=loss/premium
' ==========================================================================

Public Sub P050_ExposureLossRatio()
    Dim ws As Worksheet, dict As Object, r As Long, k As Variant, strOut As String
    Set ws = I_Sheet("P050_Exposure"): ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("State", "TIV", "Premium", "Loss")
    ws.Range("A2").Value = "FL": ws.Range("B2").Value = 1000000: ws.Range("C2").Value = 20000: ws.Range("D2").Value = 15000
    ws.Range("A3").Value = "TX": ws.Range("B3").Value = 800000: ws.Range("C3").Value = 16000: ws.Range("D3").Value = 4000
    ws.Range("A4").Value = "FL": ws.Range("B4").Value = 500000: ws.Range("C4").Value = 10000: ws.Range("D4").Value = 5000
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To 4: dict(ws.Cells(r, 1).Value) = dict(ws.Cells(r, 1).Value) + ws.Cells(r, 2).Value: Next r
    For Each k In dict.Keys: strOut = strOut & k & " TIV=" & Format(dict(k), "#,##0") & vbCrLf: Next k
    strOut = strOut & "Overall Loss Ratio=" & Format(Application.Sum(ws.Range("D2:D4")) / Application.Sum(ws.Range("C2:C4")), "0.0%")
    MsgBox strOut
End Sub
