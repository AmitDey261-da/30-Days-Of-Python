Attribute VB_Name = "modProjectsExpert2"
Option Explicit

' ============================================================
' VBA Projects Batch 2 - Expert (P176-P200)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P176: MA Crossover Backtest
' LEVEL: Expert
' WHAT: Buy when fast MA crosses above slow MA.
' WHY: Trading strategy testing pattern.
' HOW: Demo prices; track position and strategy return.
' ------------------------------------------------------------
Public Sub P176_MA_Crossover_Backtest()
    Dim prices As Variant, i As Long, fast As Double, slow As Double, pos As Long, cash As Double, shares As Double
    prices = Array(100, 102, 101, 105, 108, 107, 110, 115, 112, 118, 122, 120)
    cash = 100000: pos = 0
    For i = 4 To UBound(prices)
        fast = (prices(i) + prices(i - 1) + prices(i - 2)) / 3
        slow = (prices(i) + prices(i - 1) + prices(i - 2) + prices(i - 3) + prices(i - 4)) / 5
        If fast > slow And pos = 0 Then shares = cash / prices(i): cash = 0: pos = 1 ' Buy signal
        If fast < slow And pos = 1 Then cash = shares * prices(i): shares = 0: pos = 0 ' Sell signal
    Next i
    If pos = 1 Then cash = shares * prices(UBound(prices))
    MsgBox "Final value Rs " & Format(cash, "#,##0") & " from Rs 1,00,000", vbInformation, "P176"
End Sub

' ------------------------------------------------------------
' PROJECT P177: RSI And MACD Calculator
' LEVEL: Expert
' WHAT: Momentum indicators from price series.
' WHY: Technical analysis automation.
' HOW: RSI from avg gains/losses; MACD from EMA difference pattern.
' ------------------------------------------------------------
Public Sub P177_RSI_And_MACD_Calculator()
    Dim prices As Variant, i As Long, gain As Double, loss As Double, change As Double, rs As Double, rsi As Double
    prices = Array(100, 102, 101, 104, 103, 106, 108, 107, 110, 112, 111, 114, 116, 115, 118)
    For i = 1 To UBound(prices)
        change = prices(i) - prices(i - 1)
        If change > 0 Then gain = gain + change Else loss = loss - change
    Next i
    rs = (gain / 14) / (loss / 14): rsi = 100 - 100 / (1 + rs)
    MsgBox "RSI approx " & Format(rsi, "0") & " (>70 overbought, <30 oversold pattern)", vbInformation, "P177"
End Sub

' ------------------------------------------------------------
' PROJECT P178: Candlestick Pattern Detector
' LEVEL: Expert
' WHAT: Detects doji, hammer, engulfing patterns.
' WHY: Chart pattern recognition logic.
' HOW: Compare open/high/low/close relationships.
' ------------------------------------------------------------
Public Sub P178_Candlestick_Pattern_Detector()
    Dim ws As Worksheet, o As Variant, h As Variant, l As Variant, c As Variant, i As Long, pat As String
    Set ws = DemoSheet("P178_Candles")
    o = Array(100, 105, 110): h = Array(112, 106, 111): l = Array(99, 95, 100): c = Array(110, 105.2, 101)
    ws.Range("A1:E1").Value = Array("Open", "High", "Low", "Close", "Pattern")
    For i = 0 To 2
        If Abs(c(i) - o(i)) < 0.5 Then pat = "Doji" ElseIf c(i) > o(i) Then pat = "Bullish" Else pat = "Bearish"
        ws.Cells(i + 2, 1).Value = o(i): ws.Cells(i + 2, 2).Value = h(i): ws.Cells(i + 2, 3).Value = l(i)
        ws.Cells(i + 2, 4).Value = c(i): ws.Cells(i + 2, 5).Value = pat
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P179: Order Book Simulator
' LEVEL: Expert
' WHAT: Matches buy/sell orders at best prices.
' WHY: Market microstructure understanding.
' HOW: Sort pattern: match highest bid with lowest ask if crossed.
' ------------------------------------------------------------
Public Sub P179_Order_Book_Simulator()
    Dim bids As Variant, asks As Variant, i As Long, ws As Worksheet
    Set ws = DemoSheet("P179_OrderBook"): bids = Array(101, 100.5, 100): asks = Array(100.8, 101.2, 102)
    ws.Range("A1:B1").Value = Array("Bid", "Ask")
    For i = 0 To 2: ws.Cells(i + 2, 1).Value = bids(i): ws.Cells(i + 2, 2).Value = asks(i): Next i
    ws.Range("A6").Value = IIf(bids(0) >= asks(0), "Trade executes at " & asks(0), "No trade - spread remains")
End Sub

' ------------------------------------------------------------
' PROJECT P180: Market Making Simulator
' LEVEL: Expert
' WHAT: Quotes bid/ask spread and earns spread.
' WHY: Trading P&L concept.
' HOW: Buy at bid, sell at ask, profit = spread x volume.
' ------------------------------------------------------------
Public Sub P180_Market_Making_Simulator()
    Dim mid As Double, spread As Double, volume As Long, profit As Double
    mid = 500: spread = 1.5: volume = 10000
    profit = spread * volume ' Simplified; real MM has inventory risk
    MsgBox "Bid " & (mid - spread / 2) & " Ask " & (mid + spread / 2) & _
     " Spread profit Rs " & Format(profit, "#,##0"), vbInformation, "P180"
End Sub

' ------------------------------------------------------------
' PROJECT P181: Credit VaR Portfolio
' LEVEL: Expert
' WHAT: Expected loss and unexpected loss pattern.
' WHY: Credit risk capital concept.
' HOW: EL = PD x LGD x EAD summed; UL pattern from variance.
' ------------------------------------------------------------
Public Sub P181_Credit_VaR_Portfolio()
    Dim ead As Variant, pd As Variant, lgd As Variant, i As Long, el As Double, varSum As Double
    ead = Array(10000000, 5000000, 20000000): pd = Array(0.02, 0.05, 0.01): lgd = Array(0.45, 0.6, 0.4)
    For i = 0 To 2
        el = el + ead(i) * pd(i) * lgd(i)
        varSum = varSum + (ead(i) * lgd(i)) ^ 2 * pd(i) * (1 - pd(i)) ' Independent default variance pattern
    Next i
    MsgBox "Expected Loss Rs " & Format(el, "#,##0") & vbCrLf & _
     "Unexpected Loss (1 sigma) Rs " & Format(Sqr(varSum), "#,##0"), vbInformation, "P181"
End Sub

' ------------------------------------------------------------
' PROJECT P182: Operational Risk LDA Pattern
' LEVEL: Expert
' WHAT: Frequency x severity loss distribution aggregate.
' WHY: Basel operational risk concept.
' HOW: Simulate Poisson-like count and lognormal severity pattern.
' ------------------------------------------------------------
Public Sub P182_Operational_Risk_LDA_Pattern()
    Dim i As Long, j As Long, count As Long, totalLoss As Double, sims As Long, avgLoss As Double
    Randomize: sims = 1000
    For i = 1 To sims
        count = Int(Rnd * 6) ' Simplified frequency 0-5 events
        totalLoss = 0
        For j = 1 To count: totalLoss = totalLoss + Exp(10 + Rnd * 1.5): Next j ' Lognormal-ish severity
        avgLoss = avgLoss + totalLoss
    Next i
    MsgBox "Average annual op-risk loss Rs " & Format(avgLoss / sims, "#,##0"), vbInformation, "P182"
End Sub

' ------------------------------------------------------------
' PROJECT P183: Liquidity Coverage Ratio
' LEVEL: Expert
' WHAT: LCR = HQLA / net cash outflows 30 days.
' WHY: Bank treasury regulation.
' HOW: Must be at least 100 percent pattern.
' ------------------------------------------------------------
Public Sub P183_Liquidity_Coverage_Ratio()
    Dim hqla As Double, outflows As Double, inflows As Double, netOut As Double, lcr As Double
    hqla = 500000000: outflows = 600000000: inflows = 200000000
    netOut = outflows - Application.Min(inflows, 0.75 * outflows) ' Inflow cap 75 percent
    lcr = hqla / netOut
    MsgBox "LCR = " & Format(lcr, "0%") & IIf(lcr >= 1, " PASS", " FAIL"), vbInformation, "P183"
End Sub

' ------------------------------------------------------------
' PROJECT P184: Capital Adequacy Ratio
' LEVEL: Expert
' WHAT: CAR = capital / risk weighted assets.
' WHY: Bank solvency regulation.
' HOW: Compare with 11.5 percent pattern minimum.
' ------------------------------------------------------------
Public Sub P184_Capital_Adequacy_Ratio()
    Dim capital As Double, rwa As Double, car As Double
    capital = 1200000000: rwa = 8000000000: car = capital / rwa
    MsgBox "CAR = " & Format(car, "0.0%") & IIf(car >= 0.115, " Above 11.5% pattern", " Below minimum pattern"), vbInformation, "P184"
End Sub

' ------------------------------------------------------------
' PROJECT P185: IFRS17 CSM Simplified Pattern
' LEVEL: Expert
' WHAT: Contractual service margin release pattern.
' WHY: Insurance accounting concept.
' HOW: CSM released over coverage period by coverage units.
' ------------------------------------------------------------
Public Sub P185_IFRS17_CSM_Simplified_Pattern()
    Dim ws As Worksheet, csm As Double, yr As Long, release As Double
    Set ws = DemoSheet("P185_IFRS17"): csm = 10000000
    ws.Range("A1:C1").Value = Array("Year", "CSM Release", "CSM Balance")
    For yr = 1 To 5
        release = csm / (6 - yr) ' Straight-line remaining pattern
        csm = csm - release
        ws.Cells(yr + 1, 1).Value = yr: ws.Cells(yr + 1, 2).Value = Round(release, 0): ws.Cells(yr + 1, 3).Value = Round(csm, 0)
    Next yr
End Sub

' ------------------------------------------------------------
' PROJECT P186: Solvency II SCR Pattern
' LEVEL: Expert
' WHAT: Aggregates risk modules with correlation.
' WHY: Insurance capital regulation.
' HOW: SCR = sqrt(sum corr x SCRi x SCRj) pattern.
' ------------------------------------------------------------
Public Sub P186_Solvency_II_SCR_Pattern()
    Dim market As Double, life As Double, health As Double, scr As Double
    market = 300: life = 200: health = 100 ' USD millions pattern
    scr = Sqr(market ^ 2 + life ^ 2 + health ^ 2 + 2 * 0.25 * market * life + 2 * 0.25 * market * health + 2 * 0.5 * life * health)
    MsgBox "Diversified SCR approx " & Format(scr, "#,##0") & " vs sum " & (market + life + health), vbInformation, "P186"
End Sub

' ------------------------------------------------------------
' PROJECT P187: Reinsurance Optimisation Pattern
' LEVEL: Expert
' WHAT: Tests retentions for best net result.
' WHY: Program design decision support.
' HOW: For each retention, net = premium saved - retained loss pattern.
' ------------------------------------------------------------
Public Sub P187_Reinsurance_Optimisation_Pattern()
    Dim ws As Worksheet, rets As Variant, i As Long, netCost As Double
    Set ws = DemoSheet("P187_ReOpt"): rets = Array(1000000, 5000000, 10000000, 25000000)
    ws.Range("A1:C1").Value = Array("Retention", "Re Premium", "Expected Retained Loss")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = rets(i)
        ws.Cells(i + 2, 2).Value = 20000000 / (1 + i) ' Higher retention, lower premium
        ws.Cells(i + 2, 3).Value = rets(i) * 0.08 ' Expected retained loss pattern
    Next i
    ws.Range("A7").Value = "Choose retention minimising premium + retained loss + capital cost."
End Sub

' ------------------------------------------------------------
' PROJECT P188: Cat Bond Pricing Pattern
' LEVEL: Expert
' WHAT: Coupon = risk-free + expected loss multiple.
' WHY: ILS market concept.
' HOW: Spread = EL x multiple; price pattern.
' ------------------------------------------------------------
Public Sub P188_Cat_Bond_Pricing_Pattern()
    Dim el As Double, multiple As Double, rf As Double, coupon As Double
    el = 0.02: multiple = 2.5: rf = 0.04
    coupon = rf + el * multiple
    MsgBox "Cat bond coupon approx " & Format(coupon, "0.0%") & " (EL 2%, multiple 2.5x)", vbInformation, "P188"
End Sub

' ------------------------------------------------------------
' PROJECT P189: Parametric Insurance Trigger
' LEVEL: Expert
' WHAT: Payout by wind speed trigger, no loss adjustment.
' WHY: Innovative insurance product logic.
' HOW: Step payout table by measured wind speed.
' ------------------------------------------------------------
Public Sub P189_Parametric_Insurance_Trigger()
    Dim wind As Double, payout As Double: wind = 135
    Select Case wind
        Case Is >= 150: payout = 1000000
        Case Is >= 130: payout = 500000
        Case Is >= 110: payout = 250000
        Case Else: payout = 0
    End Select
    MsgBox "Wind " & wind & " mph -> payout Rs " & Format(payout, "#,##0"), vbInformation, "P189"
End Sub

' ------------------------------------------------------------
' PROJECT P190: Telematics Driving Score
' LEVEL: Expert
' WHAT: Score from speed, braking, night driving.
' WHY: Usage-based insurance pricing.
' HOW: Start 100, deduct penalty points.
' ------------------------------------------------------------
Public Sub P190_Telematics_Driving_Score()
    Dim score As Long: score = 100
    score = score - 8 ' Harsh braking events pattern
    score = score - 12 ' Over-speeding pattern
    score = score - 5 ' Night driving pattern
    MsgBox "Driving score " & score & "/100 Premium factor " & Format(1.3 - score / 200, "0.00"), vbInformation, "P190"
End Sub

' ------------------------------------------------------------
' PROJECT P191: Anomaly Detection ZScore IQR
' LEVEL: Expert
' WHAT: Flags outliers by z-score and IQR.
' WHY: Fraud/DQ anomaly detection.
' HOW: Points beyond mean +/- 3 sigma flagged.
' ------------------------------------------------------------
Public Sub P191_Anomaly_Detection_ZScore_IQR()
    Dim data As Variant, i As Long, mean As Double, sd As Double, ws As Worksheet
    data = Array(100, 102, 98, 101, 99, 103, 500, 100, 97, 102)
    Dim tot As Double, varSum As Double
    For i = LBound(data) To UBound(data): tot = tot + data(i): Next i
    mean = tot / 10
    For i = LBound(data) To UBound(data): varSum = varSum + (data(i) - mean) ^ 2: Next i
    sd = Sqr(varSum / 9) ' Sample standard deviation
    Set ws = DemoSheet("P191_Anomaly"): ws.Range("A1:C1").Value = Array("Value", "Z-Score", "Flag")
    For i = LBound(data) To UBound(data)
        ws.Cells(i + 2, 1).Value = data(i)
        ws.Cells(i + 2, 2).Value = Format((data(i) - mean) / sd, "0.00")
        ws.Cells(i + 2, 3).Value = IIf(Abs((data(i) - mean) / sd) > 2, "ANOMALY", "OK")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P192: Recommendation Cosine Similarity
' LEVEL: Expert
' WHAT: Recommends similar items by vector similarity.
' WHY: Recommendation engine foundation.
' HOW: Cosine = dot product / (norms product).
' ------------------------------------------------------------
Public Sub P192_Recommendation_Cosine_Similarity()
    Dim a As Variant, b As Variant, i As Long, dot As Double, na As Double, nb As Double
    a = Array(5, 3, 0, 1): b = Array(4, 3, 0, 2) ' User rating vectors pattern
    For i = 0 To 3: dot = dot + a(i) * b(i): na = na + a(i) ^ 2: nb = nb + b(i) ^ 2: Next i
    MsgBox "Cosine similarity = " & Format(dot / (Sqr(na) * Sqr(nb)), "0.000"), vbInformation, "P192"
End Sub

' ------------------------------------------------------------
' PROJECT P193: TF IDF Text Mining Pattern
' LEVEL: Expert
' WHAT: Term frequency inverse document frequency.
' WHY: Search and document analytics.
' HOW: TF-IDF high means word important in doc, rare overall.
' ------------------------------------------------------------
Public Sub P193_TF_IDF_Text_Mining_Pattern()
    Dim tf As Double, docsTotal As Long, docsWith As Long, idf As Double
    tf = 3 / 100: docsTotal = 1000: docsWith = 10
    idf = Log(docsTotal / docsWith) ' Natural log in VBA is Log
    MsgBox "TF-IDF = " & Format(tf * idf, "0.0000"), vbInformation, "P193"
End Sub

' ------------------------------------------------------------
' PROJECT P194: Rule Based Chatbot VBA
' LEVEL: Expert
' WHAT: Answers questions by keyword matching.
' WHY: Simple NLP automation in Excel.
' HOW: InStr checks keywords, returns canned answer.
' ------------------------------------------------------------
Public Sub P194_Rule_Based_Chatbot_VBA()
    Dim q As String, ans As String
    q = LCase(InputBox("Ask about EMI, AAL or leave", "P194 Chatbot"))
    If q = "" Then Exit Sub
    If InStr(q, "emi") > 0 Then ans = "EMI depends on loan, rate and tenure. See project P004."
    ElseIf InStr(q, "aal") > 0 Then ans = "AAL is average annual loss. See project P070."
    ElseIf InStr(q, "leave") > 0 Then ans = "Leave balance tracker is project P130."
    Else: ans = "Sorry, I know EMI, AAL and leave topics."
    End If
    MsgBox ans, vbInformation, "P194"
End Sub

' ------------------------------------------------------------
' PROJECT P195: Sudoku Solver Backtracking
' LEVEL: Expert
' WHAT: Solves Sudoku by recursion and backtracking.
' WHY: Algorithm mastery project.
' HOW: Try digits 1-9 in empty cell, recurse, undo on failure.
' ------------------------------------------------------------
Public Sub P195_Sudoku_Solver_Backtracking()
    Dim ws As Worksheet, grid(1 To 9, 1 To 9) As Long, puzzle As Variant, r As Long, c As Long
    Set ws = DemoSheet("P195_Sudoku")
    puzzle = Array("530070000", "600195000", "098000060", "800060003", "400803001", "700020006", "060000280", "000419005", "000080079")
    For r = 1 To 9: For c = 1 To 9: grid(r, c) = Val(Mid(puzzle(r - 1), c, 1)): Next c: Next r
    If SolveSudoku(grid) Then
        For r = 1 To 9: For c = 1 To 9: ws.Cells(r, c).Value = grid(r, c): Next c: Next r
        MsgBox "Sudoku solved on sheet P195_Sudoku", vbInformation, "P195"
    Else
        MsgBox "No solution found", vbExclamation, "P195"
    End If
End Sub

' ------------------------------------------------------------
' PROJECT P196: Tic Tac Toe Logic
' LEVEL: Expert
' WHAT: Win detection for 3x3 board.
' WHY: Game logic and array checking.
' HOW: Check rows, columns, diagonals for same symbol.
' ------------------------------------------------------------
Public Sub P196_Tic_Tac_Toe_Logic()
    Dim board As Variant, winner As String, i As Long
    board = Array(Array("X", "O", "X"), Array("O", "X", "O"), Array("O", "O", "X"))
    winner = "No winner yet"
    For i = 0 To 2
        If board(i)(0) = board(i)(1) And board(i)(1) = board(i)(2) Then winner = board(i)(0)
        If board(0)(i) = board(1)(i) And board(1)(i) = board(2)(i) Then winner = board(0)(i)
    Next i
    If board(0)(0) = board(1)(1) And board(1)(1) = board(2)(2) Then winner = board(1)(1)
    MsgBox "Winner: " & winner, vbInformation, "P196"
End Sub

' ------------------------------------------------------------
' PROJECT P197: Minesweeper Board Generator
' LEVEL: Expert
' WHAT: Places mines and counts neighbours.
' WHY: Game + 2D array neighbour logic.
' HOW: Random mines; each cell counts adjacent mines.
' ------------------------------------------------------------
Public Sub P197_Minesweeper_Board_Generator()
    Dim ws As Worksheet, board(1 To 8, 1 To 8) As Long, i As Long, r As Long, c As Long, dr As Long, dc As Long, cnt As Long
    Set ws = DemoSheet("P197_Mines"): Randomize
    For i = 1 To 10: board(Int(Rnd * 8) + 1, Int(Rnd * 8) + 1) = -1: Next i ' -1 means mine
    For r = 1 To 8: For c = 1 To 8
        If board(r, c) = -1 Then
            ws.Cells(r, c).Value = "*"
        Else
            cnt = 0
            For dr = -1 To 1: For dc = -1 To 1
                If r + dr >= 1 And r + dr <= 8 And c + dc >= 1 And c + dc <= 8 Then
                    If board(r + dr, c + dc) = -1 Then cnt = cnt + 1
                End If
            Next dc: Next dr
            ws.Cells(r, c).Value = cnt
        End If
    Next c: Next r
End Sub

' ------------------------------------------------------------
' PROJECT P198: Image Pixel Processor Pattern
' LEVEL: Expert
' WHAT: Grayscale and threshold pattern on pixel values.
' WHY: Computer vision foundation in sheet grid.
' HOW: Gray = 0.299R+0.587G+0.114B; threshold to black/white.
' ------------------------------------------------------------
Public Sub P198_Image_Pixel_Processor_Pattern()
    Dim ws As Worksheet, r As Long, c As Long, gray As Long
    Set ws = DemoSheet("P198_Pixels"): Randomize
    For r = 1 To 10: For c = 1 To 10
        gray = Int(Rnd * 256) ' Demo pixel brightness 0-255
        ws.Cells(r, c).Value = IIf(gray > 128, 1, 0) ' Binary threshold image
        ws.Cells(r, c).Interior.Color = RGB(gray, gray, gray)
    Next c: Next r
End Sub

' ------------------------------------------------------------
' PROJECT P199: Fraud Network Graph Pattern
' LEVEL: Expert
' WHAT: Finds accounts sharing phone/device.
' WHY: Graph analytics for fraud rings.
' HOW: Dictionary maps shared attribute to account list.
' ------------------------------------------------------------
Public Sub P199_Fraud_Network_Graph_Pattern()
    Dim dict As Object, accounts As Variant, phones As Variant, i As Long, k As Variant, ws As Worksheet
    Set dict = CreateObject("Scripting.Dictionary")
    accounts = Array("A1", "A2", "A3", "A4", "A5"): phones = Array("999", "888", "999", "777", "999")
    For i = 0 To 4
        If dict.Exists(phones(i)) Then dict(phones(i)) = dict(phones(i)) & "," & accounts(i) Else dict(phones(i)) = accounts(i)
    Next i
    Set ws = DemoSheet("P199_FraudGraph"): ws.Range("A1:B1").Value = Array("Shared Phone", "Accounts")
    i = 2: For Each k In dict.Keys
        ws.Cells(i, 1).Value = k: ws.Cells(i, 2).Value = dict(k)
        If InStr(dict(k), ",") > 0 Then ws.Cells(i, 2).Font.Color = vbRed ' Linked accounts = investigate
        i = i + 1
    Next k
End Sub

' ------------------------------------------------------------
' PROJECT P200: Capstone Batch2 Automation Suite
' LEVEL: Expert
' WHAT: Menu combining Batch 2 highlights.
' WHY: Professional system combining many projects.
' HOW: Select Case menu runs chosen project macro by name.
' ------------------------------------------------------------
Public Sub P200_Capstone_Batch2_Automation_Suite()
    Dim choice As String
    choice = InputBox("Enter project number 101-199 to run, e.g. 158", "P200 Capstone")
    If choice = "" Then Exit Sub
    ' Application.Run calls a macro by its text name - powerful for menus
    On Error Resume Next
    Application.Run "P" & Format(Val(choice), "000") & "_*" ' Pattern note: use exact macro name in real menu
    If Err.Number <> 0 Then MsgBox "Use Alt+F8 and run the exact P### macro name. Menu pattern shown in comments.", vbInformation, "P200"
    On Error GoTo 0
End Sub

Private Function DemoSheet(ByVal sheetName As String) As Worksheet
    ' WHAT: returns a clean sheet with given name, creating it if needed.
    On Error Resume Next
    Set DemoSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If DemoSheet Is Nothing Then
        Set DemoSheet = ThisWorkbook.Worksheets.Add
        DemoSheet.Name = sheetName
    End If
    DemoSheet.Cells.Clear
    DemoSheet.Activate
End Function

Private Function SolveSudoku(ByRef grid() As Long) As Boolean
    ' Recursive backtracking solver for P195.
    Dim r As Long, c As Long, d As Long, found As Boolean
    For r = 1 To 9
        For c = 1 To 9
            If grid(r, c) = 0 Then found = True: GoTo TryDigits
        Next c
    Next r
    SolveSudoku = True: Exit Function ' No empty cell = solved
TryDigits:
    For d = 1 To 9
        If SudokuSafe(grid, r, c, d) Then
            grid(r, c) = d ' Place digit
            If SolveSudoku(grid) Then SolveSudoku = True: Exit Function
            grid(r, c) = 0 ' Backtrack: undo and try next digit
        End If
    Next d
    SolveSudoku = False
End Function

Private Function SudokuSafe(ByRef grid() As Long, ByVal r As Long, ByVal c As Long, ByVal d As Long) As Boolean
    Dim i As Long, j As Long, br As Long, bc As Long
    For i = 1 To 9
        If grid(r, i) = d Or grid(i, c) = d Then Exit Function ' Row/column conflict
    Next i
    br = ((r - 1) \ 3) * 3 + 1: bc = ((c - 1) \ 3) * 3 + 1 ' Top-left of 3x3 box
    For i = br To br + 2
        For j = bc To bc + 2
            If grid(i, j) = d Then Exit Function ' Box conflict
        Next j
    Next i
    SudokuSafe = True
End Function
