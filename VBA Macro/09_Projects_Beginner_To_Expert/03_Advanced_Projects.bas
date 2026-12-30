Attribute VB_Name = "modProjectsAdvanced"
Option Explicit

' Advanced PROJECTS - 25 projects, each fully commented.
' HOW TO RUN: Alt+F11 import this file, Alt+F8 choose a P### macro, Run.
' SAFETY: Creates its own demo sheets. No real files deleted, no real email sent.


' Helper: return a sheet, creating it if missing. WHY: every project is self-contained.
Private Function A_Sheet(ByVal strName As String) As Worksheet
    On Error Resume Next
    Set A_Sheet = ThisWorkbook.Worksheets(strName)   ' Try to get existing sheet
    On Error GoTo 0
    If A_Sheet Is Nothing Then                        ' Nothing means not found
        Set A_Sheet = ThisWorkbook.Worksheets.Add     ' Create a new sheet
        A_Sheet.Name = strName                        ' Give it our name
    End If
End Function

' Helper: write sample employee/sales data. WHY: projects need data to practise on.
Private Sub A_Sample(ByVal ws As Worksheet)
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
' PROJECT P051: UserForm CRUD Pattern
' LEVEL: Advanced
' WHAT IT DOES: Add/Edit/Delete records pattern with validation.
' WHY USEFUL: Every office app needs CRUD. Form code pattern in comments + sheet logic runnable.
' HOW IT WORKS:
'   Step 1: Validate inputs
'   Step 2: Add row
'   Step 3: Find + update/delete
' ==========================================================================

' USERFORM PATTERN: Create frmCRUD with txtName, txtCity, btnAdd, btnDelete, lstData.
' Paste button code calling P051_AddRecord txtName.Value, txtCity.Value
Public Sub P051_AddRecord(ByVal strName As String, ByVal strCity As String)
    Dim ws As Worksheet, lngRow As Long
    If Trim(strName) = "" Then MsgBox "Name required", vbExclamation: Exit Sub ' Validation first
    Set ws = A_Sheet("P051_CRUD")
    lngRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1 ' Next empty row
    ws.Cells(lngRow, 1).Value = strName: ws.Cells(lngRow, 2).Value = strCity
End Sub
Public Sub P051_RunCRUDDemo(): P051_AddRecord "Amit", "Mumbai": MsgBox "Record added": End Sub

' ==========================================================================
' PROJECT P052: Login Form Pattern
' LEVEL: Advanced
' WHAT IT DOES: Username/password check pattern, hashed comparison note.
' WHY USEFUL: App security pattern. Never store plain password in real app.
' HOW IT WORKS:
'   Step 1: Check user
'   Step 2: Compare hash placeholder
'   Step 3: Lock after fails
' ==========================================================================

Public Function P052_CheckLogin(ByVal strUser As String, ByVal strPwd As String) As Boolean
    ' DEMO ONLY. Real app: store salted hash in database, never plain text in code.
    P052_CheckLogin = (LCase(strUser) = "amit" And strPwd = "demo123")
End Function
Public Sub P052_RunLoginDemo()
    MsgBox "Login ok? " & P052_CheckLogin("amit", "demo123")
End Sub

' ==========================================================================
' PROJECT P053: Dynamic Dependent Dropdowns
' LEVEL: Advanced
' WHAT IT DOES: City list changes by selected State.
' WHY USEFUL: Smart data entry forms.
' HOW IT WORKS:
'   Step 1: Dictionary state->cities
'   Step 2: Validation formula update
' ==========================================================================

Public Sub P053_DependentDropdown()
    Dim ws As Worksheet, strState As String, strList As String
    Set ws = A_Sheet("P053_Dropdown"): ws.Cells.Clear
    ws.Range("A1").Value = "State": ws.Range("B1").Value = "City"
    ws.Range("A2").Value = "Maharashtra": strState = ws.Range("A2").Value
    Select Case strState
        Case "Maharashtra": strList = "Mumbai,Pune,Nagpur"
        Case "Delhi": strList = "New Delhi,Dwarka,Rohini"
        Case Else: strList = "Other"
    End Select
    With ws.Range("B2").Validation: .Delete: .Add xlValidateList, Formula1:=strList: End With
End Sub

' ==========================================================================
' PROJECT P054: Web Scraping Table Pattern
' LEVEL: Advanced
' WHAT IT DOES: GET page, parse table rows pattern.
' WHY USEFUL: Collect public data. Respect site terms/robots.
' HOW IT WORKS:
'   Step 1: XMLHTTP GET
'   Step 2: HTMLDocument parse
'   Step 3: Write rows
' ==========================================================================

Public Sub P054_WebScrapingPattern()
    ' PATTERN: replace URL with a site you are allowed to scrape. Demo uses example.com
    Dim http As Object, strHtml As String
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://example.com", False   ' False = wait for response
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.Send
    If http.Status = 200 Then strHtml = http.ResponseText ' 200 = success
    Debug.Print Left(strHtml, 200)                  ' Full table parse in 03_Web_Scraping
    MsgBox "Status " & http.Status & ", bytes " & Len(strHtml)
End Sub

' ==========================================================================
' PROJECT P055: JSON Parser Mini
' LEVEL: Advanced
' WHAT IT DOES: Extract value by key from simple JSON.
' WHY USEFUL: API responses without library.
' HOW IT WORKS:
'   Step 1: Find key
'   Step 2: Extract quoted value
' ==========================================================================

Public Function P055_JsonGet(ByVal strJson As String, ByVal strKey As String) As String
    Dim lngPos As Long, lngStart As Long, lngEnd As Long
    lngPos = InStr(strJson, """" & strKey & """")   ' Find "key"
    If lngPos = 0 Then Exit Function
    lngStart = InStr(lngPos, strJson, ":") + 1
    lngStart = InStr(lngStart, strJson, """") + 1
    lngEnd = InStr(lngStart, strJson, """")
    P055_JsonGet = Mid(strJson, lngStart, lngEnd - lngStart)
End Function
Public Sub P055_RunJsonDemo()
    MsgBox P055_JsonGet("{""city"":""Mumbai"",""risk"":""High""}", "city")
End Sub

' ==========================================================================
' PROJECT P056: RegExp Email Phone Extractor
' LEVEL: Advanced
' WHAT IT DOES: Extract emails from text.
' WHY USEFUL: Cleaning contact data.
' HOW IT WORKS:
'   Step 1: RegExp pattern
'   Step 2: Execute matches
' ==========================================================================

Public Sub P056_RegExpExtract()
    Dim re As Object, matches As Object, m As Object, strOut As String
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "[\w\.-]+@[\w\.-]+\.\w+"           ' Email pattern
    re.Global = True                                ' Find all, not first only
    Set matches = re.Execute("Mail amit@test.com and priya@bank.in please")
    For Each m In matches: strOut = strOut & m.Value & vbCrLf: Next m
    MsgBox strOut
End Sub

' ==========================================================================
' PROJECT P057: SQL Server CRUD Pattern
' LEVEL: Advanced
' WHAT IT DOES: ADODB parameter query pattern.
' WHY USEFUL: Banking/CAT database work, injection-safe.
' HOW IT WORKS:
'   Step 1: Connection string placeholder
'   Step 2: Command + parameter
'   Step 3: Recordset to sheet
' ==========================================================================

Public Sub P057_SQLServerPattern()
    ' PATTERN ONLY: replace YOUR_SERVER/YOUR_DB. Prefer Windows Authentication.
    Dim conn As Object, cmd As Object, rs As Object
    Set conn = CreateObject("ADODB.Connection")
    conn.ConnectionString = "Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DB;Integrated Security=SSPI;"
    ' conn.Open  ' Uncomment in your real environment
    Set cmd = CreateObject("ADODB.Command")
    cmd.CommandText = "SELECT * FROM Exposure WHERE State = ?" ' ? = parameter, safe
    ' cmd.Parameters.Append cmd.CreateParameter(, 200, 1, 10, "FL")
    MsgBox "SQL pattern ready. See 04_SQL_Server for full guide."
End Sub

' ==========================================================================
' PROJECT P058: Bulk Import To SQL Pattern
' LEVEL: Advanced
' WHAT IT DOES: Loop sheet rows, insert with transaction pattern.
' WHY USEFUL: Loading exposure file to database.
' HOW IT WORKS:
'   Step 1: BeginTrans
'   Step 2: Insert loop
'   Step 3: Commit/Rollback
' ==========================================================================

Public Sub P058_BulkImportPattern()
    ' PATTERN: conn.BeginTrans -> loop INSERT with parameters -> conn.CommitTrans
    ' On error: conn.RollbackTrans so half data never saves. WHY: all or nothing.
    Dim ws As Worksheet, r As Long
    Set ws = A_Sheet("P058_Data"): A_Sample ws
    For r = 2 To 6
        Debug.Print "INSERT " & ws.Cells(r, 1).Value & "," & ws.Cells(r, 2).Value
    Next r
    MsgBox "Preview in Immediate Window (Ctrl+G). No database touched."
End Sub

' ==========================================================================
' PROJECT P059: API GET Pattern
' LEVEL: Advanced
' WHAT IT DOES: Call REST API, show status and JSON.
' WHY USEFUL: Modern data integration.
' HOW IT WORKS:
'   Step 1: WinHttp GET
'   Step 2: Header Accept json
'   Step 3: Parse with P055
' ==========================================================================

Public Sub P059_APIPattern()
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", "https://example.com", False
    http.SetRequestHeader "Accept", "application/json"
    http.Send
    MsgBox "API status " & http.Status & " bytes " & Len(http.ResponseText)
End Sub

' ==========================================================================
' PROJECT P060: Class Module Portfolio
' LEVEL: Advanced
' WHAT IT DOES: Portfolio class pattern: add positions, total value.
' WHY USEFUL: OOP for professional code. Class code in comments.
' HOW IT WORKS:
'   Step 1: Class holds data+methods
'   Step 2: Collection of positions
' ==========================================================================

' CLASS PATTERN: Insert > Class Module, name clsPortfolio, paste:
' Private mTotal As Double
' Public Sub AddPosition(ByVal dblValue As Double): mTotal = mTotal + dblValue: End Sub
' Public Property Get Total() As Double: Total = mTotal: End Property
Public Sub P060_ClassDemo()
    ' Runnable without class: Collection simulates positions
    Dim col As New Collection, v As Variant, dblTotal As Double
    col.Add 100000: col.Add 250000: col.Add 75000
    For Each v In col: dblTotal = dblTotal + v: Next v
    MsgBox "Portfolio total = " & Format(dblTotal, "#,##0")
End Sub

' ==========================================================================
' PROJECT P061: Event Audit Trail Pattern
' LEVEL: Advanced
' WHAT IT DOES: Log every change with user/time/old/new.
' WHY USEFUL: Compliance audit in banking.
' HOW IT WORKS:
'   Step 1: Worksheet_Change event
'   Step 2: Write log sheet
' ==========================================================================

' EVENT PATTERN: paste in Worksheet code window (not module):
' Private Sub Worksheet_Change(ByVal Target As Range)
'     ' Log Target.Address, Target.Value, Environ("USERNAME"), Now to Audit sheet
' End Sub
Public Sub P061_AuditLog(ByVal strAction As String)
    Dim ws As Worksheet, lngRow As Long
    Set ws = A_Sheet("P061_Audit")
    lngRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(lngRow, 1).Value = Now: ws.Cells(lngRow, 2).Value = Environ("USERNAME")
    ws.Cells(lngRow, 3).Value = strAction
End Sub
Public Sub P061_RunAuditDemo(): P061_AuditLog "Report generated": MsgBox "Logged": End Sub

' ==========================================================================
' PROJECT P062: Ribbon Button Installer Pattern
' LEVEL: Advanced
' WHAT IT DOES: Add button shape that runs macro.
' WHY USEFUL: User-friendly tool delivery.
' HOW IT WORKS:
'   Step 1: Add shape
'   Step 2: OnAction macro name
' ==========================================================================

Public Sub P062_AddButton()
    Dim ws As Worksheet, shp As Shape
    Set ws = A_Sheet("P062_Button"): ws.Cells.Clear
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, 20, 20, 180, 40)
    shp.TextFrame.Characters.Text = "Run Hello"
    shp.OnAction = "P001_HelloMessageBox"           ' Click runs this macro
End Sub

' ==========================================================================
' PROJECT P063: Add-In Structure Pattern
' LEVEL: Advanced
' WHAT IT DOES: How to build .xlam add-in.
' WHY USEFUL: Share tools with whole team.
' HOW IT WORKS:
'   Step 1: Save as xlam
'   Step 2: Auto_Open menu
'   Step 3: Install steps
' ==========================================================================

Public Sub P063_AddInPattern()
    ' STEPS: 1 Put macros in workbook 2 Save As Excel Add-in (.xlam)
    ' 3 File>Options>Add-ins>Go>Browse select file 4 Macros available in all files
    ' Auto_Open runs when add-in loads - use to build menu/ribbon.
    MsgBox "Add-in pattern: save .xlam, install via Options>Add-ins"
End Sub

' ==========================================================================
' PROJECT P064: Error Log System
' LEVEL: Advanced
' WHAT IT DOES: Central error handler writes log file/sheet.
' WHY USEFUL: Professional debugging.
' HOW IT WORKS:
'   Step 1: On Error GoTo
'   Step 2: Log Err.Number/Description
'   Step 3: Resume cleanup
' ==========================================================================

Public Sub P064_ErrorLogDemo()
    On Error GoTo ErrHandler
    Dim lngX As Long: lngX = 10 / 0                 ' Force error for demo
    Exit Sub
ErrHandler:
    P061_AuditLog "ERROR " & Err.Number & ": " & Err.Description
    MsgBox "Error logged: " & Err.Description, vbExclamation
End Sub

' ==========================================================================
' PROJECT P065: Array Processor 100k Rows
' LEVEL: Advanced
' WHAT IT DOES: Process big data in memory array, fast.
' WHY USEFUL: Performance expert skill.
' HOW IT WORKS:
'   Step 1: Range to array
'   Step 2: Loop memory
'   Step 3: Write back once
' ==========================================================================

Public Sub P065_ArrayProcessor()
    Dim ws As Worksheet, arr As Variant, r As Long, dblSum As Double, t As Double
    Set ws = A_Sheet("P065_Big"): A_Sample ws
    t = Timer
    arr = ws.Range("C2:C6").Value                   ' Whole range -> array in one step
    For r = 1 To UBound(arr, 1): dblSum = dblSum + arr(r, 1): Next r
    MsgBox "Sum=" & dblSum & " Time=" & Round(Timer - t, 3) & "s. Same code works for 100k rows."
End Sub

' ==========================================================================
' PROJECT P066: Fuzzy Matching
' LEVEL: Advanced
' WHAT IT DOES: Find similar names using Levenshtein distance.
' WHY USEFUL: Matching client names with spelling differences.
' HOW IT WORKS:
'   Step 1: Edit distance DP
'   Step 2: Threshold match
' ==========================================================================

Public Function P066_Levenshtein(ByVal a As String, ByVal b As String) As Long
    Dim i As Long, j As Long, d() As Long, lngCost As Long
    ReDim d(0 To Len(a), 0 To Len(b))
    For i = 0 To Len(a): d(i, 0) = i: Next i
    For j = 0 To Len(b): d(0, j) = j: Next j
    For i = 1 To Len(a)
        For j = 1 To Len(b)
            lngCost = IIf(Mid(a, i, 1) = Mid(b, j, 1), 0, 1)
            d(i, j) = Application.Min(d(i - 1, j) + 1, d(i, j - 1) + 1, d(i - 1, j - 1) + lngCost)
        Next j
    Next i
    P066_Levenshtein = d(Len(a), Len(b))
End Function
Public Sub P066_RunFuzzyDemo()
    MsgBox "Distance Mumbai/Mumbay = " & P066_Levenshtein("Mumbai", "Mumbay")
End Sub

' ==========================================================================
' PROJECT P067: Monte Carlo Simulation
' LEVEL: Advanced
' WHAT IT DOES: Simulate 10000 loss scenarios, average + percentile.
' WHY USEFUL: CAT/risk modelling core.
' HOW IT WORKS:
'   Step 1: Random loss
'   Step 2: Sort results
'   Step 3: Percentile
' ==========================================================================

Public Sub P067_MonteCarlo()
    Dim i As Long, arr() As Double, dblSum As Double
    ReDim arr(1 To 10000): Randomize
    For i = 1 To 10000
        If Rnd < 0.05 Then arr(i) = Rnd * 1000000 Else arr(i) = 0 ' 5% event chance
        dblSum = dblSum + arr(i)
    Next i
    MsgBox "Mean loss=" & Format(dblSum / 10000, "#,##0") & _
           " P95=" & Format(Application.Percentile(arr, 0.95), "#,##0")
End Sub

' ==========================================================================
' PROJECT P068: Black-Scholes Option Pricing
' LEVEL: Advanced
' WHAT IT DOES: Call option price formula.
' WHY USEFUL: Strats/quant interview project.
' HOW IT WORKS:
'   Step 1: d1 d2 formulas
'   Step 2: Norm.S.Dist
' ==========================================================================

Public Sub P068_BlackScholes()
    Dim S As Double, K As Double, T As Double, r As Double, vol As Double
    Dim d1 As Double, d2 As Double, dblCall As Double
    S = 100: K = 100: T = 1: r = 0.05: vol = 0.2
    d1 = (Log(S / K) + (r + vol ^ 2 / 2) * T) / (vol * Sqr(T))
    d2 = d1 - vol * Sqr(T)
    dblCall = S * Application.Norm_S_Dist(d1, True) - K * Exp(-r * T) * Application.Norm_S_Dist(d2, True)
    MsgBox "Call price = " & Round(dblCall, 2)
End Sub

' ==========================================================================
' PROJECT P069: VaR Calculation
' LEVEL: Advanced
' WHAT IT DOES: Historical Value at Risk 95/99%.
' WHY USEFUL: Market risk banking.
' HOW IT WORKS:
'   Step 1: Sort returns
'   Step 2: Percentile loss
' ==========================================================================

Public Sub P069_VaR()
    Dim arr As Variant
    arr = Array(-0.02, 0.01, -0.05, 0.03, -0.01, 0.02, -0.08, 0.015, -0.03, 0.005)
    MsgBox "VaR95 loss=" & Format(-Application.Percentile(arr, 0.05), "0.0%") & _
           " VaR99 loss=" & Format(-Application.Percentile(arr, 0.01), "0.0%")
End Sub

' ==========================================================================
' PROJECT P070: CAT AAL EP Curve Calculator
' LEVEL: Advanced
' WHAT IT DOES: AAL and exceedance probability from year losses.
' WHY USEFUL: Direct CAT modelling.
' HOW IT WORKS:
'   Step 1: Year loss table
'   Step 2: AAL=mean
'   Step 3: EP=count above / years
' ==========================================================================

Public Sub P070_AAL_EP()
    Dim arr As Variant, i As Long, dblSum As Double, lngAbove As Long
    arr = Array(0, 50000, 0, 200000, 10000, 0, 1000000, 30000, 0, 80000)
    For i = LBound(arr) To UBound(arr)
        dblSum = dblSum + arr(i)
        If arr(i) > 100000 Then lngAbove = lngAbove + 1
    Next i
    MsgBox "AAL=" & Format(dblSum / 10, "#,##0") & " EP(>100k)=" & Format(lngAbove / 10, "0%")
End Sub

' ==========================================================================
' PROJECT P071: Reinsurance Layer Loss Calculator
' LEVEL: Advanced
' WHAT IT DOES: Ceded loss for excess-of-loss layer.
' WHY USEFUL: Reinsurance structuring.
' HOW IT WORKS:
'   Step 1: Layer attach/limit
'   Step 2: MIN MAX formula
' ==========================================================================

Public Function P071_LayerLoss(ByVal dblGross As Double, ByVal dblAttach As Double, ByVal dblLimit As Double) As Double
    P071_LayerLoss = Application.Max(0, Application.Min(dblGross - dblAttach, dblLimit))
End Function
Public Sub P071_RunLayerDemo()
    MsgBox "Gross 800k, 500k xs 500k layer ceded = " & P071_LayerLoss(800000, 500000, 500000)
End Sub

' ==========================================================================
' PROJECT P072: Fuzzy Dedupe
' LEVEL: Advanced
' WHAT IT DOES: Flag near-duplicate names.
' WHY USEFUL: Master data cleaning.
' HOW IT WORKS:
'   Step 1: Pairwise distance
'   Step 2: Flag <=2
' ==========================================================================

Public Sub P072_FuzzyDedupe()
    Dim arr As Variant, i As Long, j As Long, strOut As String
    arr = Array("Mumbai", "Mumbay", "Delhi", "Delhii", "Pune")
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If P066_Levenshtein(arr(i), arr(j)) <= 2 Then strOut = strOut & arr(i) & " ~ " & arr(j) & vbCrLf
        Next j
    Next i
    MsgBox "Near duplicates:" & vbCrLf & strOut
End Sub

' ==========================================================================
' PROJECT P073: Scheduler OnTime
' LEVEL: Advanced
' WHAT IT DOES: Run macro after 10 seconds / daily pattern.
' WHY USEFUL: Auto report timing.
' HOW IT WORKS:
'   Step 1: Application.OnTime
'   Step 2: Cancel pattern
' ==========================================================================

Public Sub P073_Scheduler()
    Application.OnTime Now + TimeValue("00:00:10"), "P001_HelloMessageBox"
    MsgBox "Hello macro will run in 10 seconds"
End Sub

' ==========================================================================
' PROJECT P074: Progress Bar Pattern
' LEVEL: Advanced
' WHAT IT DOES: StatusBar progress during long loop.
' WHY USEFUL: User experience for long macros.
' HOW IT WORKS:
'   Step 1: StatusBar text
'   Step 2: DoEvents
'   Step 3: Restore
' ==========================================================================

Public Sub P074_ProgressBar()
    Dim i As Long
    For i = 1 To 100
        Application.StatusBar = "Processing " & i & "% " & String(i \ 5, ChrW(9608))
        DoEvents                                    ' Let Excel repaint screen
    Next i
    Application.StatusBar = False                   ' Restore normal status bar
    MsgBox "Done"
End Sub

' ==========================================================================
' PROJECT P075: Recursion Folder Tree Pattern
' LEVEL: Advanced
' WHAT IT DOES: Recursive subfolder listing pattern.
' WHY USEFUL: Advanced programming concept.
' HOW IT WORKS:
'   Step 1: Function calls itself
'   Step 2: Base case
' ==========================================================================

Public Function P075_Factorial(ByVal n As Long) As Long
    If n <= 1 Then P075_Factorial = 1 Else P075_Factorial = n * P075_Factorial(n - 1)
End Function
Public Sub P075_RunRecursionDemo()
    MsgBox "5! = " & P075_Factorial(5) & " (same idea walks folder trees)"
End Sub
