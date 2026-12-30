Attribute VB_Name = "modProjectsExpert"
Option Explicit

' Expert PROJECTS - 25 projects, each fully commented.
' HOW TO RUN: Alt+F11 import this file, Alt+F8 choose a P### macro, Run.
' SAFETY: Creates its own demo sheets. No real files deleted, no real email sent.


' Helper: return a sheet, creating it if missing. WHY: every project is self-contained.
Private Function E_Sheet(ByVal strName As String) As Worksheet
    On Error Resume Next
    Set E_Sheet = ThisWorkbook.Worksheets(strName)   ' Try to get existing sheet
    On Error GoTo 0
    If E_Sheet Is Nothing Then                        ' Nothing means not found
        Set E_Sheet = ThisWorkbook.Worksheets.Add     ' Create a new sheet
        E_Sheet.Name = strName                        ' Give it our name
    End If
End Function

' Helper: write sample employee/sales data. WHY: projects need data to practise on.
Private Sub E_Sample(ByVal ws As Worksheet)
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
' PROJECT P076: ETL Pipeline Pattern
' LEVEL: Expert
' WHAT IT DOES: Extract CSV, transform clean, load summary.
' WHY USEFUL: Data engineering in VBA pattern.
' HOW IT WORKS:
'   Step 1: Extract array
'   Step 2: Transform rules
'   Step 3: Load sheet + log
' ==========================================================================

Public Sub P076_ETLPipeline()
    Dim ws As Worksheet, r As Long, lngClean As Long
    Set ws = E_Sheet("P076_ETL"): E_Sample ws
    For r = 2 To 6                                  ' TRANSFORM: trim, proper, no negative
        ws.Cells(r, 1).Value = Application.Proper(Trim(ws.Cells(r, 1).Value))
        If ws.Cells(r, 3).Value < 0 Then ws.Cells(r, 3).Value = 0
        lngClean = lngClean + 1
    Next r
    MsgBox "ETL done. Rows processed=" & lngClean & " (Extract->Transform->Load)"
End Sub

' ==========================================================================
' PROJECT P077: Data Quality Framework
' LEVEL: Expert
' WHAT IT DOES: Rule engine: missing, range, format checks with score.
' WHY USEFUL: Professional DQ system for exposure data.
' HOW IT WORKS:
'   Step 1: Rules list
'   Step 2: Score % pass
' ==========================================================================

Public Sub P077_DQFramework()
    Dim ws As Worksheet, r As Long, lngTotal As Long, lngPass As Long
    Set ws = E_Sheet("P077_DQ"): E_Sample ws
    For r = 2 To 6
        lngTotal = lngTotal + 3
        If ws.Cells(r, 1).Value <> "" Then lngPass = lngPass + 1
        If ws.Cells(r, 3).Value > 0 Then lngPass = lngPass + 1
        If ws.Cells(r, 4).Value >= 0 And ws.Cells(r, 4).Value <= 100 Then lngPass = lngPass + 1
    Next r
    MsgBox "DQ Score = " & Format(lngPass / lngTotal, "0.0%")
End Sub

' ==========================================================================
' PROJECT P078: Reconciliation Engine
' LEVEL: Expert
' WHAT IT DOES: Match two datasets by key, report breaks.
' WHY USEFUL: Banking reconciliation expert project.
' HOW IT WORKS:
'   Step 1: Dictionary both sides
'   Step 2: Matched/missing/amount diff
' ==========================================================================

Public Sub P078_ReconEngine()
    Dim dict As Object, arrA As Variant, arrB As Variant, i As Long, strBreaks As String, strKey As String
    arrA = Array("101:500", "102:700", "103:900"): arrB = Array("101:500", "102:750", "104:100")
    Set dict = CreateObject("Scripting.Dictionary")
    For i = LBound(arrB) To UBound(arrB): dict(Split(arrB(i), ":")(0)) = Split(arrB(i), ":")(1): Next i
    For i = LBound(arrA) To UBound(arrA)
        strKey = Split(arrA(i), ":")(0)
        If Not dict.Exists(strKey) Then strBreaks = strBreaks & strKey & " missing in B" & vbCrLf
        If dict.Exists(strKey) Then
            If dict(strKey) <> Split(arrA(i), ":")(1) Then strBreaks = strBreaks & strKey & " amount diff" & vbCrLf
        End If
    Next i
    MsgBox "Breaks:" & vbCrLf & strBreaks
End Sub

' ==========================================================================
' PROJECT P079: Reporting Automation Suite
' LEVEL: Expert
' WHAT IT DOES: One click: clean, summary, chart, PDF, log.
' WHY USEFUL: Full office automation suite.
' HOW IT WORKS:
'   Step 1: Call sub-projects
'   Step 2: Log each step
' ==========================================================================

Public Sub P079_ReportingSuite()
    ' Orchestrator pattern: small macros combined into one button
    P076_ETLPipeline                                ' Step 1 clean (shows msg in demo)
    MsgBox "Suite pattern: Clean -> Summary (P028) -> Chart (P030) -> PDF (P036) -> Log (P061)"
End Sub

' ==========================================================================
' PROJECT P080: Dashboard With Slicers Pattern
' LEVEL: Expert
' WHAT IT DOES: Table + Pivot + Slicer pattern.
' WHY USEFUL: Interactive dashboard.
' HOW IT WORKS:
'   Step 1: ListObject table
'   Step 2: Pivot
'   Step 3: Slicer add
' ==========================================================================

Public Sub P080_DashboardSlicerPattern()
    Dim ws As Worksheet, lo As ListObject
    Set ws = E_Sheet("P080_Dashboard"): E_Sample ws
    On Error Resume Next: ws.ListObjects("SalesTable").Delete: On Error GoTo 0
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), , xlYes)
    lo.Name = "SalesTable": lo.TableStyle = "TableStyleMedium9"
    MsgBox "Table ready. Insert>PivotTable from SalesTable, then PivotTable Analyze>Insert Slicer."
End Sub

' ==========================================================================
' PROJECT P081: Scenario Stress Testing Engine
' LEVEL: Expert
' WHAT IT DOES: Base/bull/bear loss scenarios.
' WHY USEFUL: Risk stress testing banking/CAT.
' HOW IT WORKS:
'   Step 1: Scenario factors
'   Step 2: Apply to portfolio
' ==========================================================================

Public Sub P081_StressTesting()
    Dim dblBase As Double, arr As Variant, i As Long, strOut As String
    dblBase = 1000000: arr = Array(Array("Base", 1), Array("Adverse", 1.5), Array("Severe", 2.5))
    For i = LBound(arr) To UBound(arr)
        strOut = strOut & arr(i)(0) & " loss=" & Format(dblBase * arr(i)(1), "#,##0") & vbCrLf
    Next i
    MsgBox strOut
End Sub

' ==========================================================================
' PROJECT P082: Portfolio Optimisation Solver Pattern
' LEVEL: Expert
' WHAT IT DOES: Solver max return with risk constraint pattern.
' WHY USEFUL: Quant portfolio project.
' HOW IT WORKS:
'   Step 1: Weights cells
'   Step 2: Solver constraints pattern
' ==========================================================================

Public Sub P082_SolverPattern()
    ' PATTERN: Tools>References tick Solver. Then:
    ' SolverReset: SolverOk SetCell:="$B$10", MaxMinVal:=1, ByChange:="$B$2:$B$4"
    ' SolverAdd CellRef:="$B$5", Relation:=2, FormulaText:="1"  ' weights sum=1
    ' SolverSolve UserFinish:=True
    MsgBox "Solver pattern in comments. Enable Solver add-in first."
End Sub

' ==========================================================================
' PROJECT P083: Backtesting Pattern
' LEVEL: Expert
' WHAT IT DOES: Strategy returns vs benchmark, hit ratio.
' WHY USEFUL: Trading strategy validation.
' HOW IT WORKS:
'   Step 1: Signal vs actual
'   Step 2: Accuracy
' ==========================================================================

Public Sub P083_Backtesting()
    Dim arrSignal As Variant, arrActual As Variant, i As Long, lngHit As Long
    arrSignal = Array(1, -1, 1, 1, -1): arrActual = Array(0.02, -0.01, -0.03, 0.04, -0.02)
    For i = LBound(arrSignal) To UBound(arrSignal)
        If Sgn(arrActual(i)) = arrSignal(i) Then lngHit = lngHit + 1
    Next i
    MsgBox "Hit ratio = " & Format(lngHit / 5, "0%")
End Sub

' ==========================================================================
' PROJECT P084: Fraud Detection Rules Engine
' LEVEL: Expert
' WHAT IT DOES: Flag high amount, night time, duplicate transactions.
' WHY USEFUL: Banking fraud analytics.
' HOW IT WORKS:
'   Step 1: Rules with score
'   Step 2: Flag >=2
' ==========================================================================

Public Sub P084_FraudRules()
    Dim dblAmt As Double, lngHour As Long, lngScore As Long
    dblAmt = 250000: lngHour = 2
    If dblAmt > 100000 Then lngScore = lngScore + 1
    If lngHour < 5 Then lngScore = lngScore + 1
    If lngScore >= 2 Then MsgBox "FRAUD FLAG score=" & lngScore Else MsgBox "OK"
End Sub

' ==========================================================================
' PROJECT P085: Credit Scoring Model
' LEVEL: Expert
' WHAT IT DOES: Points for income, age, credit history -> approve/reject.
' WHY USEFUL: Lending decision model.
' HOW IT WORKS:
'   Step 1: Scorecard points
'   Step 2: Cutoff
' ==========================================================================

Public Sub P085_CreditScoring()
    Dim lngScore As Long
    lngScore = 0
    If 80000 > 50000 Then lngScore = lngScore + 30  ' Income points
    If 35 >= 25 And 35 <= 55 Then lngScore = lngScore + 20 ' Age points
    If True Then lngScore = lngScore + 40           ' Clean credit history
    MsgBox "Score=" & lngScore & " Decision=" & IIf(lngScore >= 70, "APPROVE", "REVIEW")
End Sub

' ==========================================================================
' PROJECT P086: Churn Logistic Regression VBA
' LEVEL: Expert
' WHAT IT DOES: Logistic probability from coefficients.
' WHY USEFUL: ML in VBA, no Python needed.
' HOW IT WORKS:
'   Step 1: z = b0+b1x
'   Step 2: p=1/(1+exp(-z))
' ==========================================================================

Public Sub P086_LogisticChurn()
    Dim dblZ As Double, dblP As Double
    dblZ = -2 + 0.05 * 24 - 0.8 * 1                 ' tenure months, has contract
    dblP = 1 / (1 + Exp(-dblZ))
    MsgBox "Churn probability = " & Format(dblP, "0.0%")
End Sub

' ==========================================================================
' PROJECT P087: K-Means Clustering VBA
' LEVEL: Expert
' WHAT IT DOES: Cluster points into 2 groups iterative.
' WHY USEFUL: Customer segmentation ML.
' HOW IT WORKS:
'   Step 1: Centroids
'   Step 2: Assign nearest
'   Step 3: Recalculate
' ==========================================================================

Public Sub P087_KMeans()
    Dim arr As Variant, i As Long, dblC1 As Double, dblC2 As Double
    Dim dblS1 As Double, dblS2 As Double, lngN1 As Long, lngN2 As Long, iter As Long
    arr = Array(10, 12, 11, 90, 95, 92): dblC1 = 10: dblC2 = 90
    For iter = 1 To 5
        dblS1 = 0: dblS2 = 0: lngN1 = 0: lngN2 = 0
        For i = LBound(arr) To UBound(arr)
            If Abs(arr(i) - dblC1) < Abs(arr(i) - dblC2) Then
                dblS1 = dblS1 + arr(i): lngN1 = lngN1 + 1
            Else
                dblS2 = dblS2 + arr(i): lngN2 = lngN2 + 1
            End If
        Next i
        dblC1 = dblS1 / lngN1: dblC2 = dblS2 / lngN2
    Next iter
    MsgBox "Centroids: " & Round(dblC1, 1) & " and " & Round(dblC2, 1)
End Sub

' ==========================================================================
' PROJECT P088: Linear Regression VBA
' LEVEL: Expert
' WHAT IT DOES: Slope intercept R2 from data.
' WHY USEFUL: Forecasting sales/loss trend.
' HOW IT WORKS:
'   Step 1: SLOPE INTERCEPT RSQ
'   Step 2: Predict
' ==========================================================================

Public Sub P088_LinearRegression()
    Dim arrX As Variant, arrY As Variant, dblSlope As Double, dblInt As Double
    arrX = Array(1, 2, 3, 4, 5): arrY = Array(12, 19, 31, 38, 52)
    dblSlope = Application.Slope(arrY, arrX): dblInt = Application.Intercept(arrY, arrX)
    MsgBox "y=" & Round(dblSlope, 2) & "x+" & Round(dblInt, 2) & _
           " R2=" & Round(Application.RSq(arrY, arrX), 3) & " Predict x=6: " & Round(dblSlope * 6 + dblInt, 1)
End Sub

' ==========================================================================
' PROJECT P089: Decision Tree Simple
' LEVEL: Expert
' WHAT IT DOES: Nested If tree classifier.
' WHY USEFUL: ML interpretability.
' HOW IT WORKS:
'   Step 1: Split rules
'   Step 2: Leaf decision
' ==========================================================================

Public Sub P089_DecisionTree()
    Dim dblIncome As Double, lngAge As Long, strDecision As String
    dblIncome = 90000: lngAge = 30
    If dblIncome > 70000 Then
        If lngAge >= 25 Then strDecision = "Approve" Else strDecision = "Review"
    Else
        strDecision = "Reject"
    End If
    MsgBox "Tree decision: " & strDecision
End Sub

' ==========================================================================
' PROJECT P090: Time Series Forecast
' LEVEL: Expert
' WHAT IT DOES: Moving average + exponential smoothing.
' WHY USEFUL: Demand/loss forecasting.
' HOW IT WORKS:
'   Step 1: MA3
'   Step 2: Alpha smoothing
' ==========================================================================

Public Sub P090_TimeSeriesForecast()
    Dim arr As Variant, i As Long, dblMA As Double, dblES As Double
    arr = Array(100, 110, 105, 120, 130, 125)
    dblMA = (arr(3) + arr(4) + arr(5)) / 3
    dblES = arr(0)
    For i = 1 To UBound(arr): dblES = 0.3 * arr(i) + 0.7 * dblES: Next i
    MsgBox "MA3 forecast=" & Round(dblMA, 1) & " ExpSmooth=" & Round(dblES, 1)
End Sub

' ==========================================================================
' PROJECT P091: Encryption Caesar XOR Pattern
' LEVEL: Expert
' WHAT IT DOES: Simple text encryption demo, not for real security.
' WHY USEFUL: Security concept learning.
' HOW IT WORKS:
'   Step 1: Shift letters
'   Step 2: XOR bytes
' ==========================================================================

Public Function P091_Caesar(ByVal strText As String, ByVal lngShift As Long) As String
    Dim i As Long, strOut As String
    For i = 1 To Len(strText)
        strOut = strOut & Chr((Asc(Mid(strText, i, 1)) - 65 + lngShift) Mod 26 + 65)
    Next i
    P091_Caesar = strOut
End Function
Public Sub P091_RunCryptoDemo()
    MsgBox "HELLO -> " & P091_Caesar("HELLO", 3) & " (demo only, not secure)"
End Sub

' ==========================================================================
' PROJECT P092: Compression RLE
' LEVEL: Expert
' WHAT IT DOES: Run-length encoding AAABBC -> A3B2C1.
' WHY USEFUL: Data compression concept.
' HOW IT WORKS:
'   Step 1: Count repeats
'   Step 2: Encode
' ==========================================================================

Public Sub P092_RLECompression()
    Dim strText As String, i As Long, lngCount As Long, strOut As String
    strText = "AAABBC": lngCount = 1
    For i = 2 To Len(strText) + 1
        If i <= Len(strText) And Mid(strText, i, 1) = Mid(strText, i - 1, 1) Then
            lngCount = lngCount + 1
        Else
            strOut = strOut & Mid(strText, i - 1, 1) & lngCount: lngCount = 1
        End If
    Next i
    MsgBox strText & " -> " & strOut
End Sub

' ==========================================================================
' PROJECT P093: Audit Security Log
' LEVEL: Expert
' WHAT IT DOES: Hash-chain log tamper detection pattern.
' WHY USEFUL: Compliance expert pattern.
' HOW IT WORKS:
'   Step 1: Previous hash + entry
'   Step 2: Simple checksum
' ==========================================================================

Public Sub P093_AuditHashChain()
    Dim arr As Variant, i As Long, lngHash As Long, j As Long
    arr = Array("Login", "Report", "Export")
    For i = LBound(arr) To UBound(arr)
        For j = 1 To Len(arr(i)): lngHash = (lngHash * 31 + Asc(Mid(arr(i), j, 1))) Mod 100000: Next j
        Debug.Print arr(i), "hash", lngHash         ' Changing old entry breaks chain
    Next i
    MsgBox "Hash chain in Immediate Window"
End Sub

' ==========================================================================
' PROJECT P094: Multi-Workbook Consolidator Pattern
' LEVEL: Expert
' WHAT IT DOES: Open each file, copy data, close.
' WHY USEFUL: Branch consolidation expert.
' HOW IT WORKS:
'   Step 1: Dir loop files
'   Step 2: Workbooks.Open
'   Step 3: Copy + close
' ==========================================================================

Public Sub P094_ConsolidatorPattern()
    ' PATTERN: strFile=Dir(folder&"*.xlsx"): Do While strFile<>""
    '   Set wb=Workbooks.Open(folder&strFile): copy data: wb.Close False
    '   strFile=Dir: Loop
    MsgBox "Consolidator pattern in comments. Test on copies first."
End Sub

' ==========================================================================
' PROJECT P095: Template Generator
' LEVEL: Expert
' WHAT IT DOES: Create formatted report template workbook sheets.
' WHY USEFUL: Standardised team templates.
' HOW IT WORKS:
'   Step 1: Sheets + headers
'   Step 2: Styles
'   Step 3: Print setup
' ==========================================================================

Public Sub P095_TemplateGenerator()
    Dim ws As Worksheet
    Set ws = E_Sheet("P095_Template"): ws.Cells.Clear
    ws.Range("A1").Value = "MONTHLY EXPOSURE REPORT"
    ws.Range("A1").Font.Size = 18: ws.Range("A1").Font.Bold = True
    ws.Range("A3:E3").Value = Array("State", "TIV", "Premium", "Loss", "Loss Ratio")
    ws.Range("A3:E3").Font.Bold = True
    ws.Columns("A:E").AutoFit
End Sub

' ==========================================================================
' PROJECT P096: Unit Test Framework VBA
' LEVEL: Expert
' WHAT IT DOES: AssertEqual tests with pass/fail report.
' WHY USEFUL: Professional code quality.
' HOW IT WORKS:
'   Step 1: Assert helper
'   Step 2: Run tests
'   Step 3: Count pass
' ==========================================================================

Private lngPass As Long, lngFail As Long
Private Sub AssertEqual(ByVal varExpected As Variant, ByVal varActual As Variant, ByVal strName As String)
    If varExpected = varActual Then lngPass = lngPass + 1 Else lngFail = lngFail + 1: Debug.Print "FAIL " & strName
End Sub
Public Sub P096_RunUnitTests()
    lngPass = 0: lngFail = 0
    AssertEqual 4, 2 + 2, "Add"
    AssertEqual "MUMBAI", UCase("Mumbai"), "Upper"
    AssertEqual 300000, P071_LayerLoss(800000, 500000, 500000), "LayerLoss"
    MsgBox "Pass=" & lngPass & " Fail=" & lngFail
End Sub

' ==========================================================================
' PROJECT P097: Deployment Version Checker
' LEVEL: Expert
' WHAT IT DOES: Check workbook version, warn if old.
' WHY USEFUL: Tool distribution control.
' HOW IT WORKS:
'   Step 1: Version constant
'   Step 2: Compare
' ==========================================================================

Public Sub P097_VersionChecker()
    Const strCurrent As String = "2.1"
    Dim strFileVersion As String: strFileVersion = "2.0"
    If strFileVersion <> strCurrent Then MsgBox "Update available: " & strCurrent, vbExclamation
End Sub

' ==========================================================================
' PROJECT P098: Genetic Algorithm Optimiser
' LEVEL: Expert
' WHAT IT DOES: Evolve solutions to maximise function.
' WHY USEFUL: Advanced optimisation AI.
' HOW IT WORKS:
'   Step 1: Population
'   Step 2: Fitness
'   Step 3: Mutate best
' ==========================================================================

Public Sub P098_GeneticAlgorithm()
    Dim arrPop(1 To 20) As Double, i As Long, gen As Long, dblBest As Double
    Randomize
    For i = 1 To 20: arrPop(i) = Rnd * 10: Next i
    For gen = 1 To 50
        dblBest = arrPop(1)
        For i = 2 To 20: If arrPop(i) > dblBest Then dblBest = arrPop(i)
        Next i
        For i = 1 To 20: arrPop(i) = dblBest + (Rnd - 0.5) * (5 / gen): Next i ' Mutate around best
    Next gen
    MsgBox "Best x near 10: " & Round(dblBest, 3)
End Sub

' ==========================================================================
' PROJECT P099: Neural Network Perceptron VBA
' LEVEL: Expert
' WHAT IT DOES: Single neuron train AND gate.
' WHY USEFUL: AI/ML foundation in VBA.
' HOW IT WORKS:
'   Step 1: Weights
'   Step 2: Sigmoid
'   Step 3: Gradient update
' ==========================================================================

Public Sub P099_Perceptron()
    Dim w1 As Double, w2 As Double, b As Double, epoch As Long, i As Long
    Dim arrX As Variant, arrY As Variant, dblZ As Double, dblP As Double, dblErr As Double
    arrX = Array(Array(0, 0), Array(0, 1), Array(1, 0), Array(1, 1)): arrY = Array(0, 0, 0, 1)
    w1 = 0.1: w2 = 0.1: b = 0
    For epoch = 1 To 500
        For i = 0 To 3
            dblZ = w1 * arrX(i)(0) + w2 * arrX(i)(1) + b
            dblP = 1 / (1 + Exp(-dblZ)): dblErr = arrY(i) - dblP
            w1 = w1 + 0.5 * dblErr * arrX(i)(0): w2 = w2 + 0.5 * dblErr * arrX(i)(1): b = b + 0.5 * dblErr
        Next i
    Next epoch
    MsgBox "Trained AND gate. w1=" & Round(w1, 2) & " w2=" & Round(w2, 2) & " b=" & Round(b, 2)
End Sub

' ==========================================================================
' PROJECT P100: Capstone Professional Automation System
' LEVEL: Expert
' WHAT IT DOES: Complete system blueprint combining all 99 projects.
' WHY USEFUL: Final expert capstone: design document in code comments + menu.
' HOW IT WORKS:
'   Step 1: Menu of tools
'   Step 2: Error log
'   Step 3: Audit
'   Step 4: Version
' ==========================================================================

Public Sub P100_CapstoneMenu()
    ' CAPSTONE BLUEPRINT (build in your .xlsm):
    ' 1 UserForm menu (P051) 2 Login (P052) 3 Import CSV/SQL (P032/P057)
    ' 4 DQ Framework (P077) 5 Recon Engine (P078) 6 Dashboard (P031/P080)
    ' 7 Charts/Pivot (P029/P030) 8 PDF+Email draft (P035/P036)
    ' 9 Audit+Error log (P061/P064) 10 Unit tests (P096) 11 Version check (P097)
    Dim strChoice As String
    strChoice = InputBox("1=DQ Score  2=Recon  3=Credit Score", "Capstone Menu")
    Select Case strChoice
        Case "1": P077_DQFramework
        Case "2": P078_ReconEngine
        Case "3": P085_CreditScoring
        Case Else: MsgBox "Cancelled"
    End Select
End Sub
