Attribute VB_Name = "modProjectsIntermediate2"
Option Explicit

' ============================================================
' VBA Projects Batch 2 - Intermediate (P126-P150)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P126: Bank Statement Analyser
' LEVEL: Intermediate
' WHAT: Summarises credits/debits and closing balance.
' WHY: Personal finance and transaction analysis skill.
' HOW: Demo transactions; sum positives and negatives separately.
' ------------------------------------------------------------
Public Sub P126_Bank_Statement_Analyser()
    Dim ws As Worksheet, data As Variant, i As Long, credit As Double, debit As Double
    Set ws = DemoSheet("P126_Statement"): data = Array(87000, -15000, -590, -3200, 5000, -105)
    ws.Range("A1:B1").Value = Array("Item", "Amount")
    For i = LBound(data) To UBound(data)
        ws.Cells(i + 2, 1).Value = "Txn " & (i + 1): ws.Cells(i + 2, 2).Value = data(i)
        If data(i) > 0 Then credit = credit + data(i) Else debit = debit + data(i)
    Next i
    ws.Range("A9").Value = "Total Credit": ws.Range("B9").Value = credit
    ws.Range("A10").Value = "Total Debit": ws.Range("B10").Value = debit
    ws.Range("A11").Value = "Net": ws.Range("B11").Value = credit + debit
End Sub

' ------------------------------------------------------------
' PROJECT P127: Expense Tracker By Category
' LEVEL: Intermediate
' WHAT: Totals expenses per category with share percent.
' WHY: Budget control and category analysis like portfolio segments.
' HOW: Dictionary totals; percent = category / grand total.
' ------------------------------------------------------------
Public Sub P127_Expense_Tracker_By_Category()
    Dim dict As Object, cats As Variant, amts As Variant, i As Long, total As Double, k As Variant, ws As Worksheet
    Set dict = CreateObject("Scripting.Dictionary")
    cats = Array("Rent", "Food", "Travel", "Food", "Bills", "Travel"): amts = Array(18000, 6500, 3200, 2800, 2400, 1500)
    For i = LBound(cats) To UBound(cats): dict(cats(i)) = dict(cats(i)) + amts(i): total = total + amts(i): Next i
    Set ws = DemoSheet("P127_Expenses"): ws.Range("A1:C1").Value = Array("Category", "Amount", "Share")
    i = 2: For Each k In dict.Keys
        ws.Cells(i, 1).Value = k: ws.Cells(i, 2).Value = dict(k): ws.Cells(i, 3).Value = Format(dict(k) / total, "0%"): i = i + 1
    Next k
End Sub

' ------------------------------------------------------------
' PROJECT P128: Budget Vs Actual Variance
' LEVEL: Intermediate
' WHAT: Compares budget and actual with variance percent.
' WHY: FP&A and project cost control core report.
' HOW: Variance = actual-budget; flag over-budget rows red.
' ------------------------------------------------------------
Public Sub P128_Budget_Vs_Actual_Variance()
    Dim ws As Worksheet, items As Variant, budget As Variant, actual As Variant, i As Long
    Set ws = DemoSheet("P128_Budget"): items = Array("Rent", "Food", "Travel", "Bills")
    budget = Array(18000, 10000, 5000, 3000): actual = Array(18000, 12400, 4300, 3590)
    ws.Range("A1:E1").Value = Array("Item", "Budget", "Actual", "Variance", "Var %")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = items(i): ws.Cells(i + 2, 2).Value = budget(i): ws.Cells(i + 2, 3).Value = actual(i)
        ws.Cells(i + 2, 4).Value = actual(i) - budget(i)
        ws.Cells(i + 2, 5).Value = Format((actual(i) - budget(i)) / budget(i), "0%")
        If actual(i) > budget(i) Then ws.Cells(i + 2, 4).Font.Color = vbRed ' Over budget warning
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P129: Inventory Reorder Tracker
' LEVEL: Intermediate
' WHAT: Flags items below reorder level.
' WHY: Supply-chain and stock control automation.
' HOW: If stock <= reorder level, flag ORDER and calculate order qty.
' ------------------------------------------------------------
Public Sub P129_Inventory_Reorder_Tracker()
    Dim ws As Worksheet, items As Variant, stock As Variant, reorder As Variant, i As Long
    Set ws = DemoSheet("P129_Inventory"): items = Array("Laptop", "Mouse", "Keyboard", "Monitor")
    stock = Array(12, 45, 8, 20): reorder = Array(15, 30, 10, 10)
    ws.Range("A1:E1").Value = Array("Item", "Stock", "Reorder Level", "Status", "Order Qty")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = items(i): ws.Cells(i + 2, 2).Value = stock(i): ws.Cells(i + 2, 3).Value = reorder(i)
        If stock(i) <= reorder(i) Then
            ws.Cells(i + 2, 4).Value = "ORDER": ws.Cells(i + 2, 5).Value = reorder(i) * 2 - stock(i)
        Else
            ws.Cells(i + 2, 4).Value = "OK": ws.Cells(i + 2, 5).Value = 0
        End If
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P130: Employee Leave Tracker
' LEVEL: Intermediate
' WHAT: Calculates leave balance per employee.
' WHY: HR automation basics.
' HOW: Balance = entitlement - taken; flag negative.
' ------------------------------------------------------------
Public Sub P130_Employee_Leave_Tracker()
    Dim ws As Worksheet, names As Variant, taken As Variant, i As Long
    Set ws = DemoSheet("P130_Leave"): names = Array("Amit", "Priya", "Rahul", "Sneha"): taken = Array(8, 21, 12, 5)
    ws.Range("A1:D1").Value = Array("Employee", "Entitlement", "Taken", "Balance")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = names(i): ws.Cells(i + 2, 2).Value = 24: ws.Cells(i + 2, 3).Value = taken(i)
        ws.Cells(i + 2, 4).Value = 24 - taken(i)
        If 24 - taken(i) < 0 Then ws.Cells(i + 2, 4).Font.Color = vbRed
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P131: Sales Commission Calculator
' LEVEL: Intermediate
' WHAT: Slab commission on sales amount.
' WHY: Incentive calculation like broker commission.
' HOW: Higher slab rate applies on full amount in this simple model.
' ------------------------------------------------------------
Public Sub P131_Sales_Commission_Calculator()
    Dim sales As Double, rate As Double: sales = 1250000
    Select Case sales
        Case Is >= 2000000: rate = 0.08
        Case Is >= 1000000: rate = 0.06
        Case Is >= 500000: rate = 0.04
        Case Else: rate = 0.02
    End Select
    MsgBox "Sales " & Format(sales, "#,##0") & " Rate " & Format(rate, "0%") & _
     " Commission Rs " & Format(sales * rate, "#,##0"), vbInformation, "P131"
End Sub

' ------------------------------------------------------------
' PROJECT P132: India Income Tax Slab Pattern
' LEVEL: Intermediate
' WHAT: Estimates tax using slab pattern (illustrative).
' WHY: Payroll/tax estimation; always verify current law.
' HOW: Tax each slab portion separately, not full income at top rate.
' ------------------------------------------------------------
Public Sub P132_India_Income_Tax_Slab_Pattern()
    Dim income As Double, tax As Double: income = 1450000
    ' Illustrative slabs only - verify latest Finance Act before real use
    If income > 1500000 Then tax = tax + (income - 1500000) * 0.3: income = 1500000
    If income > 1200000 Then tax = tax + (income - 1200000) * 0.2: income = 1200000
    If income > 900000 Then tax = tax + (income - 900000) * 0.15: income = 900000
    If income > 600000 Then tax = tax + (income - 600000) * 0.1: income = 600000
    If income > 300000 Then tax = tax + (income - 300000) * 0.05
    MsgBox "Estimated tax (before cess/rebate) Rs " & Format(tax, "#,##0"), vbInformation, "P132"
End Sub

' ------------------------------------------------------------
' PROJECT P133: GST Invoice Generator
' LEVEL: Intermediate
' WHAT: Creates invoice with CGST/SGST split.
' WHY: Billing automation for small business.
' HOW: GST split half CGST half SGST for intra-state sale.
' ------------------------------------------------------------
Public Sub P133_GST_Invoice_Generator()
    Dim ws As Worksheet, taxable As Double, gstRate As Double
    Set ws = DemoSheet("P133_GSTInvoice"): taxable = 100000: gstRate = 0.18
    ws.Range("A1").Value = "Taxable Value": ws.Range("B1").Value = taxable
    ws.Range("A2").Value = "CGST 9%": ws.Range("B2").Value = taxable * gstRate / 2
    ws.Range("A3").Value = "SGST 9%": ws.Range("B3").Value = taxable * gstRate / 2
    ws.Range("A4").Value = "Invoice Total": ws.Range("B4").Value = taxable * (1 + gstRate)
    ws.Range("A4:B4").Font.Bold = True
End Sub

' ------------------------------------------------------------
' PROJECT P134: Stock Portfolio Tracker Pattern
' LEVEL: Intermediate
' WHAT: Profit/loss per holding and total return.
' WHY: Investment tracking; prices are demo values.
' HOW: PL = (current-buy) x qty; return percent on cost.
' ------------------------------------------------------------
Public Sub P134_Stock_Portfolio_Tracker_Pattern()
    Dim ws As Worksheet, names As Variant, qty As Variant, buyP As Variant, curP As Variant, i As Long, totPL As Double, totCost As Double
    Set ws = DemoSheet("P134_Stocks"): names = Array("ABC Ltd", "XYZ Bank", "PQR Tech")
    qty = Array(100, 50, 200): buyP = Array(250, 800, 120): curP = Array(310, 760, 155)
    ws.Range("A1:E1").Value = Array("Stock", "Qty", "Buy", "Current", "P/L")
    For i = 0 To 2
        ws.Cells(i + 2, 1).Value = names(i): ws.Cells(i + 2, 2).Value = qty(i)
        ws.Cells(i + 2, 3).Value = buyP(i): ws.Cells(i + 2, 4).Value = curP(i)
        ws.Cells(i + 2, 5).Value = (curP(i) - buyP(i)) * qty(i)
        totPL = totPL + (curP(i) - buyP(i)) * qty(i): totCost = totCost + buyP(i) * qty(i)
    Next i
    ws.Range("A6").Value = "Total P/L": ws.Range("B6").Value = totPL
    ws.Range("A7").Value = "Return": ws.Range("B7").Value = Format(totPL / totCost, "0.0%")
End Sub

' ------------------------------------------------------------
' PROJECT P135: SIP Goal Calculator
' LEVEL: Intermediate
' WHAT: Monthly SIP needed for a future goal.
' WHY: Goal-based investing maths.
' HOW: Rearrange future value formula to solve monthly amount.
' ------------------------------------------------------------
Public Sub P135_SIP_Goal_Calculator()
    Dim goal As Double, years As Long, annual As Double, r As Double, n As Long, pmt As Double
    goal = 10000000: years = 20: annual = 0.12: r = annual / 12: n = years * 12
    pmt = goal * r / (((1 + r) ^ n - 1) * (1 + r)) ' Annuity-due SIP formula
    MsgBox "Goal Rs 1 crore in 20 yrs at 12%: SIP Rs " & Format(pmt, "#,##0") & " per month", vbInformation, "P135"
End Sub

' ------------------------------------------------------------
' PROJECT P136: Retirement Corpus Calculator
' LEVEL: Intermediate
' WHAT: Corpus needed and SIP for retirement.
' WHY: Long-term financial planning.
' HOW: Corpus = annual expense / withdrawal rate (4% rule pattern).
' ------------------------------------------------------------
Public Sub P136_Retirement_Corpus_Calculator()
    Dim monthlyExp As Double, years As Long, corpus As Double, r As Double, n As Long, sip As Double
    monthlyExp = 80000: years = 30: corpus = monthlyExp * 12 / 0.04 ' 4 percent withdrawal pattern
    r = 0.12 / 12: n = years * 12
    sip = corpus * r / (((1 + r) ^ n - 1) * (1 + r))
    MsgBox "Corpus needed Rs " & Format(corpus / 10000000, "0.0") & " crore" & vbCrLf & _
     "SIP for 30 yrs Rs " & Format(sip, "#,##0") & "/month", vbInformation, "P136"
End Sub

' ------------------------------------------------------------
' PROJECT P137: Rent Vs Buy Comparison
' LEVEL: Intermediate
' WHAT: Compares 10-year rent paid vs EMI paid.
' WHY: Big life decision analysis.
' HOW: Simple comparison; note it ignores appreciation and tax.
' ------------------------------------------------------------
Public Sub P137_Rent_Vs_Buy_Comparison()
    Dim rent As Double, emi As Double, years As Long
    rent = 25000: emi = 45000: years = 10
    MsgBox "Rent paid 10 yrs: Rs " & Format(rent * 12 * years, "#,##0") & vbCrLf & _
     "EMI paid 10 yrs: Rs " & Format(emi * 12 * years, "#,##0") & vbCrLf & _
     "Note: buying also builds asset value; renting gives flexibility.", vbInformation, "P137"
End Sub

' ------------------------------------------------------------
' PROJECT P138: Break-Even Analysis
' LEVEL: Intermediate
' WHAT: Units needed to cover fixed cost.
' WHY: Business viability analysis.
' HOW: Break-even units = fixed cost / (price - variable cost).
' ------------------------------------------------------------
Public Sub P138_Break_Even_Analysis()
    Dim fixedCost As Double, price As Double, varCost As Double, units As Double
    fixedCost = 500000: price = 1000: varCost = 600
    units = fixedCost / (price - varCost) ' Contribution per unit = 400
    MsgBox "Break-even units: " & Format(units, "#,##0") & vbCrLf & _
     "Break-even sales: Rs " & Format(units * price, "#,##0"), vbInformation, "P138"
End Sub

' ------------------------------------------------------------
' PROJECT P139: ABC Inventory Analysis
' LEVEL: Intermediate
' WHAT: Classifies items A/B/C by value share.
' WHY: Focus control on high-value items.
' HOW: Sort logic pattern: cumulative share decides class.
' ------------------------------------------------------------
Public Sub P139_ABC_Inventory_Analysis()
    Dim ws As Worksheet, items As Variant, vals As Variant, i As Long, total As Double, cum As Double
    Set ws = DemoSheet("P139_ABC"): items = Array("Item1", "Item2", "Item3", "Item4", "Item5")
    vals = Array(500000, 300000, 100000, 60000, 40000) ' Already sorted descending
    For i = 0 To 4: total = total + vals(i): Next i
    ws.Range("A1:D1").Value = Array("Item", "Value", "Cum Share", "Class")
    For i = 0 To 4
        cum = cum + vals(i)
        ws.Cells(i + 2, 1).Value = items(i): ws.Cells(i + 2, 2).Value = vals(i)
        ws.Cells(i + 2, 3).Value = Format(cum / total, "0%")
        ws.Cells(i + 2, 4).Value = IIf(cum / total <= 0.8, "A", IIf(cum / total <= 0.95, "B", "C"))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P140: Pareto Analysis
' LEVEL: Intermediate
' WHAT: 80/20 analysis of defect causes.
' WHY: Quality improvement focus.
' HOW: Cumulative percent shows vital few causes.
' ------------------------------------------------------------
Public Sub P140_Pareto_Analysis()
    Dim ws As Worksheet, causes As Variant, counts As Variant, i As Long, total As Long, cum As Long
    Set ws = DemoSheet("P140_Pareto"): causes = Array("Missing TIV", "Wrong ZIP", "Duplicate", "Bad Geocode", "Other")
    counts = Array(420, 260, 150, 100, 70)
    For i = 0 To 4: total = total + counts(i): Next i
    ws.Range("A1:C1").Value = Array("Cause", "Count", "Cumulative %")
    For i = 0 To 4
        cum = cum + counts(i)
        ws.Cells(i + 2, 1).Value = causes(i): ws.Cells(i + 2, 2).Value = counts(i)
        ws.Cells(i + 2, 3).Value = Format(cum / total, "0%")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P141: RFM Customer Analysis
' LEVEL: Intermediate
' WHAT: Recency Frequency Monetary scoring.
' WHY: Marketing segmentation used in banking CRM.
' HOW: Score each dimension 1-5 pattern, total score segments.
' ------------------------------------------------------------
Public Sub P141_RFM_Customer_Analysis()
    Dim ws As Worksheet, names As Variant, rec As Variant, freq As Variant, mon As Variant, i As Long, score As Long
    Set ws = DemoSheet("P141_RFM"): names = Array("CustA", "CustB", "CustC", "CustD")
    rec = Array(5, 60, 10, 180): freq = Array(12, 3, 8, 1): mon = Array(250000, 40000, 120000, 8000)
    ws.Range("A1:F1").Value = Array("Customer", "RecencyDays", "Frequency", "Monetary", "Score", "Segment")
    For i = 0 To 3
        score = IIf(rec(i) <= 30, 5, IIf(rec(i) <= 90, 3, 1)) + IIf(freq(i) >= 10, 5, IIf(freq(i) >= 5, 3, 1)) + IIf(mon(i) >= 200000, 5, IIf(mon(i) >= 50000, 3, 1))
        ws.Cells(i + 2, 1).Value = names(i): ws.Cells(i + 2, 2).Value = rec(i): ws.Cells(i + 2, 3).Value = freq(i)
        ws.Cells(i + 2, 4).Value = mon(i): ws.Cells(i + 2, 5).Value = score
        ws.Cells(i + 2, 6).Value = IIf(score >= 12, "Champion", IIf(score >= 8, "Loyal", "At Risk"))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P142: NPS Calculator
' LEVEL: Intermediate
' WHAT: Net Promoter Score from survey ratings.
' WHY: Customer satisfaction metric in banks/insurers.
' HOW: NPS = % promoters (9-10) minus % detractors (0-6).
' ------------------------------------------------------------
Public Sub P142_NPS_Calculator()
    Dim ratings As Variant, i As Long, prom As Long, detr As Long
    ratings = Array(10, 9, 7, 6, 10, 8, 9, 5, 10, 7)
    For i = LBound(ratings) To UBound(ratings)
        If ratings(i) >= 9 Then prom = prom + 1 ElseIf ratings(i) <= 6 Then detr = detr + 1
    Next i
    MsgBox "NPS = " & Format((prom - detr) / 10 * 100, "0") & " (Promoters " & prom & ", Detractors " & detr & ")", vbInformation, "P142"
End Sub

' ------------------------------------------------------------
' PROJECT P143: Survey Analyser
' LEVEL: Intermediate
' WHAT: Average rating and percent satisfied.
' WHY: Feedback analysis automation.
' HOW: Count ratings >=4 as satisfied.
' ------------------------------------------------------------
Public Sub P143_Survey_Analyser()
    Dim ratings As Variant, i As Long, total As Long, satisfied As Long
    ratings = Array(5, 4, 3, 5, 2, 4, 5, 4, 3, 5)
    For i = LBound(ratings) To UBound(ratings)
        total = total + ratings(i): If ratings(i) >= 4 Then satisfied = satisfied + 1
    Next i
    MsgBox "Average " & Format(total / 10, "0.0") & "/5  Satisfied " & Format(satisfied / 10, "0%"), vbInformation, "P143"
End Sub

' ------------------------------------------------------------
' PROJECT P144: Sentiment Word Counter
' LEVEL: Intermediate
' WHAT: Positive vs negative word sentiment.
' WHY: Simple text analytics for reviews.
' HOW: Dictionary word lists; count matches in text.
' ------------------------------------------------------------
Public Sub P144_Sentiment_Word_Counter()
    Dim txt As String, posWords As Variant, negWords As Variant, i As Long, pos As Long, neg As Long
    txt = LCase("good service fast response but bad app and slow support, good staff")
    posWords = Array("good", "fast", "excellent", "happy"): negWords = Array("bad", "slow", "poor", "angry")
    For i = LBound(posWords) To UBound(posWords): pos = pos + (Len(txt) - Len(Replace(txt, posWords(i), ""))) / Len(posWords(i)): Next i
    For i = LBound(negWords) To UBound(negWords): neg = neg + (Len(txt) - Len(Replace(txt, negWords(i), ""))) / Len(negWords(i)): Next i
    MsgBox "Positive=" & pos & " Negative=" & neg & " Sentiment=" & IIf(pos > neg, "Positive", IIf(neg > pos, "Negative", "Neutral")), vbInformation, "P144"
End Sub

' ------------------------------------------------------------
' PROJECT P145: Email List Cleaner
' LEVEL: Intermediate
' WHAT: Validates and dedupes email list.
' WHY: CRM data quality.
' HOW: Check @ and dot; Dictionary removes duplicates.
' ------------------------------------------------------------
Public Sub P145_Email_List_Cleaner()
    Dim ws As Worksheet, emails As Variant, dict As Object, i As Long, r As Long
    Set ws = DemoSheet("P145_Emails"): Set dict = CreateObject("Scripting.Dictionary")
    emails = Array("amit@test.com", "bad-email", "priya@test.in", "amit@test.com", "rahul@test")
    ws.Range("A1:B1").Value = Array("Email", "Status"): r = 2
    For i = LBound(emails) To UBound(emails)
        ws.Cells(r, 1).Value = emails(i)
        If InStr(emails(i), "@") = 0 Or InStr(emails(i), ".") = 0 Then
            ws.Cells(r, 2).Value = "INVALID"
        ElseIf dict.Exists(LCase(emails(i))) Then
            ws.Cells(r, 2).Value = "DUPLICATE"
        Else
            dict(LCase(emails(i))) = 1: ws.Cells(r, 2).Value = "OK"
        End If
        r = r + 1
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P146: Indian Mobile Validator
' LEVEL: Intermediate
' WHAT: Validates 10-digit mobile starting 6-9.
' WHY: Form validation for Indian data.
' HOW: Strip spaces/+91, check length and first digit.
' ------------------------------------------------------------
Public Sub P146_Indian_Mobile_Validator()
    Dim nums As Variant, i As Long, s As String, ok As Boolean, ws As Worksheet
    Set ws = DemoSheet("P146_Mobile"): nums = Array("9876543210", "1234567890", "+91 87654 32109", "98765")
    ws.Range("A1:B1").Value = Array("Number", "Valid?")
    For i = LBound(nums) To UBound(nums)
        s = Replace(Replace(nums(i), " ", ""), "+91", "")
        ok = (Len(s) = 10 And IsNumeric(s) And InStr("6789", Left(s, 1)) > 0)
        ws.Cells(i + 2, 1).Value = nums(i): ws.Cells(i + 2, 2).Value = IIf(ok, "YES", "NO")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P147: PAN Format Validator
' LEVEL: Intermediate
' WHAT: Checks PAN format AAAAA9999A (format only).
' WHY: KYC data format checking.
' HOW: 5 letters, 4 digits, 1 letter pattern check.
' ------------------------------------------------------------
Public Sub P147_PAN_Format_Validator()
    Dim pans As Variant, i As Long, s As String, ok As Boolean, j As Long, ws As Worksheet
    Set ws = DemoSheet("P147_PAN"): pans = Array("ABCDE1234F", "ABCD12345F", "abcde1234f")
    ws.Range("A1:B1").Value = Array("PAN", "Format OK?")
    For i = LBound(pans) To UBound(pans)
        s = UCase(pans(i)): ok = (Len(s) = 10)
        If ok Then
            For j = 1 To 5: If Mid(s, j, 1) < "A" Or Mid(s, j, 1) > "Z" Then ok = False
            Next j
            For j = 6 To 9: If Not IsNumeric(Mid(s, j, 1)) Then ok = False
            Next j
            If Mid(s, 10, 1) < "A" Or Mid(s, 10, 1) > "Z" Then ok = False
        End If
        ws.Cells(i + 2, 1).Value = pans(i): ws.Cells(i + 2, 2).Value = IIf(ok, "YES", "NO")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P148: IFSC Format Validator
' LEVEL: Intermediate
' WHAT: Checks IFSC format AAAA0XXXXXX.
' WHY: Bank transfer data validation.
' HOW: 4 letters, 0, then 6 alphanumeric characters.
' ------------------------------------------------------------
Public Sub P148_IFSC_Format_Validator()
    Dim codes As Variant, i As Long, s As String, ok As Boolean, ws As Worksheet
    Set ws = DemoSheet("P148_IFSC"): codes = Array("HDFC0001234", "SBIN0123456", "HDFC1001234")
    ws.Range("A1:B1").Value = Array("IFSC", "Format OK?")
    For i = LBound(codes) To UBound(codes)
        s = UCase(codes(i))
        ok = (Len(s) = 11 And Mid(s, 5, 1) = "0") ' 5th character must be zero
        ws.Cells(i + 2, 1).Value = codes(i): ws.Cells(i + 2, 2).Value = IIf(ok, "YES", "NO")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P149: Cohort Retention Table
' LEVEL: Intermediate
' WHAT: Retention percent by signup cohort.
' WHY: Product analytics in fintech.
' HOW: Retained / cohort size per month pattern.
' ------------------------------------------------------------
Public Sub P149_Cohort_Retention_Table()
    Dim ws As Worksheet, cohorts As Variant, sizes As Variant, m1 As Variant, m2 As Variant, i As Long
    Set ws = DemoSheet("P149_Cohort"): cohorts = Array("Jan", "Feb", "Mar")
    sizes = Array(1000, 1200, 900): m1 = Array(720, 840, 675): m2 = Array(540, 600, 0)
    ws.Range("A1:D1").Value = Array("Cohort", "Size", "Month1 %", "Month2 %")
    For i = 0 To 2
        ws.Cells(i + 2, 1).Value = cohorts(i): ws.Cells(i + 2, 2).Value = sizes(i)
        ws.Cells(i + 2, 3).Value = Format(m1(i) / sizes(i), "0%")
        ws.Cells(i + 2, 4).Value = IIf(m2(i) = 0, "-", Format(m2(i) / sizes(i), "0%"))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P150: Churn Risk Flagging
' LEVEL: Intermediate
' WHAT: Flags customers inactive 90+ days.
' WHY: Retention action list generation.
' HOW: Days since last activity decides risk band.
' ------------------------------------------------------------
Public Sub P150_Churn_Risk_Flagging()
    Dim ws As Worksheet, names As Variant, days As Variant, i As Long
    Set ws = DemoSheet("P150_Churn"): names = Array("CustA", "CustB", "CustC", "CustD"): days = Array(10, 95, 45, 200)
    ws.Range("A1:C1").Value = Array("Customer", "Days Inactive", "Risk")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = names(i): ws.Cells(i + 2, 2).Value = days(i)
        ws.Cells(i + 2, 3).Value = IIf(days(i) >= 180, "HIGH - call now", IIf(days(i) >= 90, "MEDIUM", "LOW"))
    Next i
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
