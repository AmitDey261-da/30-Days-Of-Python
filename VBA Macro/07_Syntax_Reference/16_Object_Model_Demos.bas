Attribute VB_Name = "modObjectModelDemos"
Option Explicit
'====================================================================
' 16_Object_Model_Demos.bas
' Runnable demos for 03_Excel_Object_Model_Descriptive.md and
' 07_ADODB_Web_Objects_Descriptive.md.
' How to run: Alt+F11 > File > Import File > choose this file.
' Put cursor inside any Demo_ Sub and press F5.
' Watch results in Immediate Window (Ctrl+G).
' Demos create their own demo sheet "DemoData" - safe to run.
' NOTE: syntax-checked by inspection, not tested in Excel.
'====================================================================

'--------------------------------------------------------------------
' Helper: create small CAT-style demo data, return the sheet.
'--------------------------------------------------------------------
Private Function GetDemoSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("DemoData")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "DemoData"
    End If
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("State", "TIV", "Loss", "Factor")
    ws.Range("A2:D2").Value = Array("FL", 5000000, 250000, 1.2)
    ws.Range("A3:D3").Value = Array("TX", 3000000, 90000, 1.1)
    ws.Range("A4:D4").Value = Array("FL", 2000000, 150000, 1.2)
    ws.Range("A5:D5").Value = Array("LA", 1000000, 80000, 1.3)
    ws.Range("A6:D6").Value = Array("FL", 4000000, 0, 1.2)
    Set GetDemoSheet = ws
End Function

'--------------------------------------------------------------------
' Demo 1: Application speed pattern + StatusBar + Cursor
' WHY: ScreenUpdating/Calculation/EnableEvents off = much faster.
' WHEN: any macro touching many cells. Always restore, even on error.
'--------------------------------------------------------------------
Public Sub Demo_ApplicationSpeedPattern()
    Dim ws As Worksheet, i As Long
    Set ws = GetDemoSheet()
    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.Cursor = xlWait
    For i = 2 To 6
        Application.StatusBar = "Processing row " & i & " of 6"
        ws.Cells(i, 5).Value = ws.Cells(i, 2).Value * ws.Cells(i, 4).Value
    Next i
    ws.Range("E1").Value = "AdjTIV"
CleanUp:
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Debug.Print "Demo_ApplicationSpeedPattern done"
End Sub

'--------------------------------------------------------------------
' Demo 2: Last row / last column with End(xlUp) / End(xlToLeft)
' WHY: data size changes every submission; never hard-code row 1000.
'--------------------------------------------------------------------
Public Sub Demo_LastRowColumn()
    Dim ws As Worksheet, lngLastRow As Long, lngLastCol As Long
    Set ws = GetDemoSheet()
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lngLastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Debug.Print "Last row = " & lngLastRow & ", Last col = " & lngLastCol
    Debug.Print "UsedRange = " & ws.UsedRange.Address
    Debug.Print "CurrentRegion = " & ws.Range("A1").CurrentRegion.Address
End Sub

'--------------------------------------------------------------------
' Demo 3: Value vs Value2 vs Text vs Formula
'--------------------------------------------------------------------
Public Sub Demo_ValueTextFormula()
    Dim ws As Worksheet
    Set ws = GetDemoSheet()
    ws.Range("B8").Formula = "=SUM(B2:B6)"
    ws.Range("B8").NumberFormat = "#,##0"
    Debug.Print "Formula : " & ws.Range("B8").Formula
    Debug.Print "Value   : " & ws.Range("B8").Value
    Debug.Print "Value2  : " & ws.Range("B8").Value2
    Debug.Print "Text    : " & ws.Range("B8").Text
    Debug.Print "Address : " & ws.Range("B8").Address
End Sub

'--------------------------------------------------------------------
' Demo 4: Offset / Resize / Union / Intersect / Areas
'--------------------------------------------------------------------
Public Sub Demo_OffsetResizeUnion()
    Dim ws As Worksheet, rng As Range, u As Range, x As Range
    Set ws = GetDemoSheet()
    Set rng = ws.Range("A1").Offset(1, 0).Resize(5, 4)   ' A2:D6
    Debug.Print "Offset+Resize = " & rng.Address & ", cells = " & rng.Count
    Set u = Union(ws.Range("A2:A6"), ws.Range("C2:C6"))
    Debug.Print "Union areas = " & u.Areas.Count & ", cells = " & u.Count
    Set x = Intersect(ws.Range("A1:D6"), ws.Range("B1:B10"))
    If Not x Is Nothing Then Debug.Print "Intersect = " & x.Address
End Sub

'--------------------------------------------------------------------
' Demo 5: Array transfer - fastest read/process/write
' WHY: one read + one write beats 20,000 cell accesses.
'--------------------------------------------------------------------
Public Sub Demo_ArrayTransfer()
    Dim ws As Worksheet, arr As Variant, i As Long, dblTotal As Double
    Set ws = GetDemoSheet()
    arr = ws.Range("A2:D6").Value2          ' read all at once
    For i = LBound(arr, 1) To UBound(arr, 1)
        If arr(i, 1) = "FL" Then dblTotal = dblTotal + arr(i, 2)
    Next i
    Debug.Print "Florida total TIV = " & Format(dblTotal, "#,##0")
    ws.Range("A9").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
    Debug.Print "Copied block to A9"
End Sub

'--------------------------------------------------------------------
' Demo 6: Find / FindNext - locate all Florida rows
' MISTAKE avoided: check Is Nothing; stop when back at first address.
'--------------------------------------------------------------------
Public Sub Demo_FindAll()
    Dim ws As Worksheet, f As Range, strFirst As String
    Set ws = GetDemoSheet()
    Set f = ws.Columns(1).Find(What:="FL", LookIn:=xlValues, LookAt:=xlWhole)
    If f Is Nothing Then
        Debug.Print "FL not found": Exit Sub
    End If
    strFirst = f.Address
    Do
        Debug.Print "FL at row " & f.Row & ", TIV " & f.Offset(0, 1).Value
        Set f = ws.Columns(1).FindNext(f)
    Loop While Not f Is Nothing And f.Address <> strFirst
End Sub

'--------------------------------------------------------------------
' Demo 7: SpecialCells blanks + visible (filtered) cells
'--------------------------------------------------------------------
Public Sub Demo_SpecialCells()
    Dim ws As Worksheet, rng As Range
    Set ws = GetDemoSheet()
    ws.Range("C6").ClearContents            ' make a blank loss
    On Error Resume Next
    Set rng = ws.Range("A2:D6").SpecialCells(xlCellTypeBlanks)
    On Error GoTo 0
    If Not rng Is Nothing Then Debug.Print "Blank cells: " & rng.Address
    ws.Range("A1:D6").AutoFilter Field:=1, Criteria1:="FL"
    Debug.Print "Visible FL rows (incl header): " & _
        ws.Range("A1:D6").SpecialCells(xlCellTypeVisible).Rows.Count
    ws.AutoFilterMode = False
End Sub

'--------------------------------------------------------------------
' Demo 8: WorksheetFunction safe vs crashing + Evaluate
'--------------------------------------------------------------------
Public Sub Demo_WorksheetFunctionSafe()
    Dim ws As Worksheet, v As Variant
    Set ws = GetDemoSheet()
    ' Safe: Application.VLookup returns error value, no crash
    v = Application.VLookup("TX", ws.Range("A2:D6"), 2, False)
    Debug.Print "TX TIV = " & v
    v = Application.VLookup("NY", ws.Range("A2:D6"), 2, False)
    If IsError(v) Then Debug.Print "NY not found - handled, no crash"
    ' Evaluate a formula string
    Debug.Print "SUM via Evaluate = " & Application.Evaluate("SUM(DemoData!B2:B6)")
    Debug.Print "SUM via WorksheetFunction = " & _
        Application.WorksheetFunction.Sum(ws.Range("B2:B6"))
    Debug.Print "SUMIF FL = " & Application.WorksheetFunction.SumIf( _
        ws.Range("A2:A6"), "FL", ws.Range("B2:B6"))
End Sub

'--------------------------------------------------------------------
' Demo 9: Formula fill in one assignment + freeze to values
'--------------------------------------------------------------------
Public Sub Demo_FormulaFill()
    Dim ws As Worksheet
    Set ws = GetDemoSheet()
    ws.Range("E1").Value = "LossRatio"
    ws.Range("E2:E6").Formula = "=IF(B2=0,0,C2/B2)"   ' relative refs adjust
    ws.Range("E2:E6").NumberFormat = "0.00%"
    Debug.Print "E2 formula: " & ws.Range("E2").Formula
    Debug.Print "E3 formula: " & ws.Range("E3").Formula
    ' Freeze snapshot: values replace formulas
    ' With ws.Range("E2:E6"): .Value = .Value: End With
End Sub

'--------------------------------------------------------------------
' Demo 10: Sort object + RemoveDuplicates on a copy
'--------------------------------------------------------------------
Public Sub Demo_SortObject()
    Dim ws As Worksheet
    Set ws = GetDemoSheet()
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range("B2:B6"), Order:=xlDescending
        .SetRange ws.Range("A1:D6")
        .Header = xlYes
        .Apply
    End With
    Debug.Print "Sorted by TIV descending. Top state: " & ws.Range("A2").Value
End Sub

'--------------------------------------------------------------------
' Demo 11: Conditional formatting + data validation + defined name
'--------------------------------------------------------------------
Public Sub Demo_FormattingValidationName()
    Dim ws As Worksheet
    Set ws = GetDemoSheet()
    With ws.Range("C2:C6")
        .FormatConditions.Delete
        With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, _
                                   Formula1:="100000")
            .Interior.Color = RGB(255, 199, 206)
            .Font.Color = RGB(156, 0, 6)
        End With
    End With
    With ws.Range("A8:A20").Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="FL,TX,LA,NY"
        .ErrorTitle = "Invalid state"
        .ErrorMessage = "Please pick from the list."
        .ShowError = True
    End With
    On Error Resume Next
    ThisWorkbook.Names("ExposureData").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add "ExposureData", ws.Range("A1:D6")
    Debug.Print "Name ExposureData -> " & Range("ExposureData").Address
End Sub

'--------------------------------------------------------------------
' Demo 12: Excel Table (ListObject) + structured reference
'--------------------------------------------------------------------
Public Sub Demo_ListObject()
    Dim ws As Worksheet, tbl As ListObject
    Set ws = GetDemoSheet()
    On Error Resume Next
    ws.ListObjects("ExposureTable").Unlist
    On Error GoTo 0
    Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), , xlYes)
    tbl.Name = "ExposureTable"
    tbl.TableStyle = "TableStyleMedium2"
    Debug.Print "Table rows: " & tbl.DataBodyRange.Rows.Count
    Debug.Print "TIV column sum: " & _
        Application.WorksheetFunction.Sum(tbl.ListColumns("TIV").DataBodyRange)
    ws.Range("F1").Formula = "=SUM(ExposureTable[TIV])"
    Debug.Print "Structured ref result: " & ws.Range("F1").Value
End Sub

'--------------------------------------------------------------------
' Demo 13: Chart creation from data
'--------------------------------------------------------------------
Public Sub Demo_CreateChart()
    Dim ws As Worksheet, co As ChartObject
    Set ws = GetDemoSheet()
    ' Summary by state in G:H first
    ws.Range("G1:H1").Value = Array("State", "TotalTIV")
    ws.Range("G2").Value = "FL": ws.Range("H2").Formula = "=SUMIF(A:A,G2,B:B)"
    ws.Range("G3").Value = "TX": ws.Range("H3").Formula = "=SUMIF(A:A,G3,B:B)"
    ws.Range("G4").Value = "LA": ws.Range("H4").Formula = "=SUMIF(A:A,G4,B:B)"
    For Each co In ws.ChartObjects: co.Delete: Next co
    Set co = ws.ChartObjects.Add(Left:=350, Top:=20, Width:=420, Height:=260)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData ws.Range("G1:H4")
        .HasTitle = True
        .ChartTitle.Text = "Total TIV by State"
        .HasLegend = False
    End With
    Debug.Print "Chart created"
End Sub

'--------------------------------------------------------------------
' Demo 14: PivotTable creation
'--------------------------------------------------------------------
Public Sub Demo_CreatePivot()
    Dim ws As Worksheet, wsP As Worksheet, pc As PivotCache, pt As PivotTable
    Set ws = GetDemoSheet()
    On Error Resume Next
    Set wsP = ThisWorkbook.Worksheets("DemoPivot")
    On Error GoTo 0
    If wsP Is Nothing Then
        Set wsP = ThisWorkbook.Worksheets.Add
        wsP.Name = "DemoPivot"
    End If
    wsP.Cells.Clear
    Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:D6"))
    Set pt = pc.CreatePivotTable(wsP.Range("A3"), "PivotExposure")
    pt.PivotFields("State").Orientation = xlRowField
    pt.AddDataField pt.PivotFields("TIV"), "Sum of TIV", xlSum
    pt.AddDataField pt.PivotFields("Loss"), "Sum of Loss", xlSum
    pt.TableStyle2 = "PivotStyleMedium9"
    Debug.Print "Pivot created on DemoPivot"
End Sub

'--------------------------------------------------------------------
' Demo 15: Dictionary grouping - total TIV by state (reconciliation core)
'--------------------------------------------------------------------
Public Sub Demo_DictionaryGrouping()
    Dim ws As Worksheet, dict As Object, arr As Variant, i As Long, k As Variant
    Set ws = GetDemoSheet()
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1                    ' vbTextCompare, set BEFORE adding
    arr = ws.Range("A2:B6").Value2
    For i = LBound(arr, 1) To UBound(arr, 1)
        dict(arr(i, 1)) = dict(arr(i, 1)) + arr(i, 2)
    Next i
    For Each k In dict.Keys
        Debug.Print k & " total TIV = " & Format(dict(k), "#,##0")
    Next k
    Debug.Print "FL exists? " & dict.Exists("FL") & ", NY exists? " & dict.Exists("NY")
End Sub

'--------------------------------------------------------------------
' Demo 16: FileSystemObject - check, write, read text file
'--------------------------------------------------------------------
Public Sub Demo_FileSystemObject()
    Dim fso As Object, ts As Object, strPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    strPath = fso.BuildPath(fso.GetSpecialFolder(2), "vba_demo.txt")  ' Temp
    Set ts = fso.CreateTextFile(strPath, True)
    ts.WriteLine "State,TotalTIV"
    ts.WriteLine "FL,11000000"
    ts.Close
    Debug.Print "Exists? " & fso.FileExists(strPath)
    Debug.Print "Extension: " & fso.GetExtensionName(strPath)
    Set ts = fso.OpenTextFile(strPath, 1)    ' 1 = ForReading
    Debug.Print ts.ReadAll
    ts.Close
    fso.DeleteFile strPath
    Debug.Print "Temp file deleted"
End Sub

'--------------------------------------------------------------------
' Demo 17: RegExp - validate and extract
'--------------------------------------------------------------------
Public Sub Demo_RegExp()
    Dim re As Object, matches As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[A-Z]{2}$"                ' exactly 2 capital letters
    Debug.Print "FL valid? " & re.Test("FL")
    Debug.Print "Florida valid? " & re.Test("Florida")
    re.Global = True
    re.Pattern = "\d+"                       ' all numbers
    Set matches = re.Execute("Policy 12345 year 2026")
    Debug.Print "Numbers found: " & matches.Count & _
                ", first = " & matches(0).Value
End Sub

'--------------------------------------------------------------------
' Demo 18: GetOpenFilename + FileDialog (interactive - dialogs appear)
'--------------------------------------------------------------------
Public Sub Demo_FilePickers()
    Dim vFile As Variant
    vFile = Application.GetOpenFilename( _
        "CSV Files (*.csv),*.csv,Excel Files (*.xlsx;*.xlsm),*.xlsx;*.xlsm", _
        Title:="Select exposure file")
    If vFile = False Then
        Debug.Print "User cancelled"
    Else
        Debug.Print "Selected: " & vFile
    End If
End Sub

'--------------------------------------------------------------------
' Demo 19: ADODB pattern (template - replace YOUR_SERVER/YOUR_DB)
' Kept as commented skeleton so F5 never tries a real connection.
' Full working code: 04_SQL_Server/modSQLServer.bas
'--------------------------------------------------------------------
Public Sub Demo_ADODB_Pattern()
    Debug.Print "ADODB pattern:"
    Debug.Print "  Set cn = CreateObject(""ADODB.Connection"")"
    Debug.Print "  cn.Open ""Provider=MSOLEDBSQL;Server=YOUR_SERVER;"" & _"
    Debug.Print "          ""Database=YOUR_DB;Trusted_Connection=yes;"""
    Debug.Print "  Set rs = cn.Execute(""SELECT State, SUM(TIV) FROM Exposure GROUP BY State"")"
    Debug.Print "  ws.Range(""A2"").CopyFromRecordset rs"
    Debug.Print "  rs.Close: cn.Close"
End Sub

'--------------------------------------------------------------------
' Demo 20: HTTP GET pattern (template - needs internet, check Status)
' Full working code: 03_Web_Scraping/modWebScraping.bas
'--------------------------------------------------------------------
Public Sub Demo_HTTP_Pattern()
    Debug.Print "HTTP pattern:"
    Debug.Print "  Set http = CreateObject(""MSXML2.XMLHTTP"")"
    Debug.Print "  http.Open ""GET"", url, False"
    Debug.Print "  http.SetRequestHeader ""User-Agent"", ""Mozilla/5.0"""
    Debug.Print "  http.Send"
    Debug.Print "  If http.Status = 200 Then strText = http.ResponseText"
End Sub
