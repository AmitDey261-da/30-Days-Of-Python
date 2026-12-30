Attribute VB_Name = "modProjectsAdvanced2"
Option Explicit

' ============================================================
' VBA Projects Batch 2 - Advanced (P151-P175)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P151: Option Greeks Calculator
' LEVEL: Advanced
' WHAT: Delta/Gamma/Theta/Vega pattern for call option.
' WHY: Trading desk analytics.
' HOW: Black-Scholes Greeks formulas with normal PDF/CDF.
' ------------------------------------------------------------
Public Sub P151_Option_Greeks_Calculator()
    Dim S As Double, K As Double, T As Double, r As Double, sigma As Double
    S = 100: K = 100: T = 0.5: r = 0.05: sigma = 0.2
    Dim d1 As Double, d2 As Double
    d1 = (Log(S / K) + (r + 0.5 * sigma ^ 2) * T) / (sigma * Sqr(T)): d2 = d1 - sigma * Sqr(T)
    Dim delta As Double, gamma As Double, vega As Double
    delta = NormCDF(d1) ' Helper below
    gamma = NormPDF(d1) / (S * sigma * Sqr(T))
    vega = S * NormPDF(d1) * Sqr(T) / 100 ' Per 1 percent vol move
    MsgBox "Delta=" & Format(delta, "0.000") & " Gamma=" & Format(gamma, "0.0000") & " Vega=" & Format(vega, "0.000"), vbInformation, "P151"
End Sub

' ------------------------------------------------------------
' PROJECT P152: Bond Price YTM Duration
' LEVEL: Advanced
' WHAT: Bond price, duration from cashflows.
' WHY: Fixed income analytics for treasury roles.
' HOW: Discount each coupon; duration = weighted time of PVs.
' ------------------------------------------------------------
Public Sub P152_Bond_Price_YTM_Duration()
    Dim face As Double, coupon As Double, y As Double, years As Long, t As Long
    Dim price As Double, weighted As Double, cf As Double
    face = 1000: coupon = 70: y = 0.08: years = 5
    For t = 1 To years
        cf = coupon: If t = years Then cf = cf + face ' Last year coupon + principal
        price = price + cf / (1 + y) ^ t
        weighted = weighted + t * cf / (1 + y) ^ t
    Next t
    MsgBox "Bond price=" & Format(price, "0.00") & " Macaulay duration=" & Format(weighted / price, "0.00") & " yrs", vbInformation, "P152"
End Sub

' ------------------------------------------------------------
' PROJECT P153: Yield Curve Interpolation
' LEVEL: Advanced
' WHAT: Linear interpolation of yield for any maturity.
' WHY: Pricing bonds between known tenors.
' HOW: Find bracketing tenors, interpolate straight line.
' ------------------------------------------------------------
Public Sub P153_Yield_Curve_Interpolation()
    Dim tenors As Variant, yields As Variant, target As Double, i As Long, result As Double
    tenors = Array(1, 2, 3, 5, 10): yields = Array(0.06, 0.065, 0.07, 0.075, 0.08): target = 4
    For i = LBound(tenors) To UBound(tenors) - 1
        If target >= tenors(i) And target <= tenors(i + 1) Then
            result = yields(i) + (yields(i + 1) - yields(i)) * (target - tenors(i)) / (tenors(i + 1) - tenors(i))
        End If
    Next i
    MsgBox "4-year yield interpolated = " & Format(result, "0.00%"), vbInformation, "P153"
End Sub

' ------------------------------------------------------------
' PROJECT P154: Portfolio Variance Covariance
' LEVEL: Advanced
' WHAT: Two-asset portfolio risk.
' WHY: Diversification maths.
' HOW: Var = w1^2 s1^2 + w2^2 s2^2 + 2 w1 w2 cov.
' ------------------------------------------------------------
Public Sub P154_Portfolio_Variance_Covariance()
    Dim w1 As Double, w2 As Double, s1 As Double, s2 As Double, corr As Double, varP As Double
    w1 = 0.6: w2 = 0.4: s1 = 0.18: s2 = 0.1: corr = 0.3
    varP = w1 ^ 2 * s1 ^ 2 + w2 ^ 2 * s2 ^ 2 + 2 * w1 * w2 * corr * s1 * s2
    MsgBox "Portfolio volatility = " & Format(Sqr(varP), "0.0%") & " (less than weighted avg due to diversification)", vbInformation, "P154"
End Sub

' ------------------------------------------------------------
' PROJECT P155: Sharpe Ratio Calculator
' LEVEL: Advanced
' WHAT: Risk-adjusted return of portfolio.
' WHY: Performance measurement.
' HOW: Sharpe = (return - riskfree) / volatility.
' ------------------------------------------------------------
Public Sub P155_Sharpe_Ratio_Calculator()
    Dim ret As Double, rf As Double, vol As Double
    ret = 0.14: rf = 0.06: vol = 0.16
    MsgBox "Sharpe ratio = " & Format((ret - rf) / vol, "0.00") & " (>1 is generally good)", vbInformation, "P155"
End Sub

' ------------------------------------------------------------
' PROJECT P156: Efficient Frontier Random Portfolios
' LEVEL: Advanced
' WHAT: Random weights, return vs risk scatter data.
' WHY: Portfolio optimisation concept.
' HOW: Generate random weights summing to 1, compute return/risk.
' ------------------------------------------------------------
Public Sub P156_Efficient_Frontier_Random_Portfolios()
    Dim ws As Worksheet, i As Long, w As Double, ret As Double, risk As Double
    Set ws = DemoSheet("P156_Frontier"): Randomize
    ws.Range("A1:C1").Value = Array("Weight Asset1", "Return", "Risk")
    For i = 1 To 50
        w = Rnd ' Random weight 0 to 1
        ret = w * 0.14 + (1 - w) * 0.08
        risk = Sqr(w ^ 2 * 0.18 ^ 2 + (1 - w) ^ 2 * 0.1 ^ 2 + 2 * w * (1 - w) * 0.3 * 0.18 * 0.1)
        ws.Cells(i + 1, 1).Value = Format(w, "0%"): ws.Cells(i + 1, 2).Value = Format(ret, "0.0%"): ws.Cells(i + 1, 3).Value = Format(risk, "0.0%")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P157: Loan Default Probability
' LEVEL: Advanced
' WHAT: Logistic PD from borrower features.
' WHY: Credit risk modelling.
' HOW: PD = 1/(1+exp(-z)), z from weighted features.
' ------------------------------------------------------------
Public Sub P157_Loan_Default_Probability()
    Dim income As Double, debtRatio As Double, creditScore As Long, z As Double, pd As Double
    income = 900000: debtRatio = 0.45: creditScore = 680
    z = -2 + debtRatio * 4 - (creditScore - 600) / 100 - income / 2000000 ' Illustrative coefficients
    pd = 1 / (1 + Exp(-z))
    MsgBox "Probability of default = " & Format(pd, "0.0%"), vbInformation, "P157"
End Sub

' ------------------------------------------------------------
' PROJECT P158: Insurance Frequency Severity Pricing
' LEVEL: Advanced
' WHAT: Pure premium = frequency x severity.
' WHY: Actuarial pricing foundation, links CS2.
' HOW: Expected loss per policy plus expense/profit loading.
' ------------------------------------------------------------
Public Sub P158_Insurance_Frequency_Severity_Pricing()
    Dim freq As Double, severity As Double, pure As Double, loaded As Double
    freq = 0.04: severity = 250000 ' 4 percent chance, avg claim 2.5 lakh
    pure = freq * severity
    loaded = pure * 1.35 ' 35 percent for expenses and profit
    MsgBox "Pure premium Rs " & Format(pure, "#,##0") & " Loaded premium Rs " & Format(loaded, "#,##0"), vbInformation, "P158"
End Sub

' ------------------------------------------------------------
' PROJECT P159: Chain Ladder Reserving
' LEVEL: Advanced
' WHAT: Projects ultimate claims from triangle.
' WHY: Actuarial reserving core method.
' HOW: Age-to-age factors applied to latest diagonal.
' ------------------------------------------------------------
Public Sub P159_Chain_Ladder_Reserving()
    Dim ws As Worksheet, paid As Variant, factors As Variant, i As Long, ultimate As Double
    Set ws = DemoSheet("P159_ChainLadder")
    paid = Array(800, 950, 1100): factors = Array(1.25, 1.12, 1.05) ' Development factors pattern
    ws.Range("A1:C1").Value = Array("Accident Year", "Paid To Date", "Ultimate")
    For i = 0 To 2
        ultimate = paid(i)
        Dim j As Long: For j = i To 2: ultimate = ultimate * factors(j): Next j ' Apply remaining factors
        ws.Cells(i + 2, 1).Value = 2024 + i: ws.Cells(i + 2, 2).Value = paid(i): ws.Cells(i + 2, 3).Value = Round(ultimate, 0)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P160: Bornhuetter Ferguson Method
' LEVEL: Advanced
' WHAT: Ultimate = actual + expected unreported.
' WHY: Reserving when data is immature.
' HOW: BF blends actual paid with expected ultimate.
' ------------------------------------------------------------
Public Sub P160_Bornhuetter_Ferguson_Method()
    Dim expectedUlt As Double, pctReported As Double, actual As Double, bfUlt As Double
    expectedUlt = 1200: pctReported = 0.65: actual = 800
    bfUlt = actual + expectedUlt * (1 - pctReported) ' Unreported part from expectation
    MsgBox "BF ultimate = " & Format(bfUlt, "#,##0") & " Reserve = " & Format(bfUlt - actual, "#,##0"), vbInformation, "P160"
End Sub

' ------------------------------------------------------------
' PROJECT P161: Exposure Curve And PML
' LEVEL: Advanced
' WHAT: Loss ratio at return periods, PML estimate.
' WHY: CAT modelling output interpretation.
' HOW: Demo EP points; PML at 1-in-200 interpolated.
' ------------------------------------------------------------
Public Sub P161_Exposure_Curve_And_PML()
    Dim ws As Worksheet, rp As Variant, loss As Variant, i As Long
    Set ws = DemoSheet("P161_PML"): rp = Array(10, 20, 50, 100, 250, 500)
    loss = Array(120, 210, 420, 650, 1050, 1500) ' USD millions pattern
    ws.Range("A1:B1").Value = Array("Return Period", "Loss USDm")
    For i = 0 To 5: ws.Cells(i + 2, 1).Value = "1 in " & rp(i): ws.Cells(i + 2, 2).Value = loss(i): Next i
    ws.Range("A9").Value = "Approx 1-in-200 PML between 100 and 250 points: interpolate in log space in real work."
End Sub

' ------------------------------------------------------------
' PROJECT P162: Deductible Limit Loss Calculator
' LEVEL: Advanced
' WHAT: Ground-up to insurer loss after deductible/limit.
' WHY: Reinsurance structure maths you use daily.
' HOW: Insurer pays min(max(loss-deductible,0), limit).
' ------------------------------------------------------------
Public Sub P162_Deductible_Limit_Loss_Calculator()
    Dim losses As Variant, i As Long, ded As Double, lim As Double, insurer As Double, ws As Worksheet
    Set ws = DemoSheet("P162_DedLimit"): losses = Array(50000, 300000, 2000000, 8000000)
    ded = 100000: lim = 1000000
    ws.Range("A1:C1").Value = Array("Ground Up", "Insurer Pays", "Insured Retains")
    For i = LBound(losses) To UBound(losses)
        insurer = losses(i) - ded: If insurer < 0 Then insurer = 0: If insurer > lim Then insurer = lim
        ws.Cells(i + 2, 1).Value = losses(i): ws.Cells(i + 2, 2).Value = insurer: ws.Cells(i + 2, 3).Value = losses(i) - insurer
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P163: Reinstatement Premium Calculator
' LEVEL: Advanced
' WHAT: Premium to reinstate reinsurance limit after loss.
' WHY: Reinsurance contract economics.
' HOW: Reinstatement = rate x (loss/limit) x original premium pattern.
' ------------------------------------------------------------
Public Sub P163_Reinstatement_Premium_Calculator()
    Dim origPrem As Double, limitAmt As Double, lossAmt As Double, rate As Double, reinPrem As Double
    origPrem = 5000000: limitAmt = 100000000: lossAmt = 40000000: rate = 1 ' 100 percent pro-rata
    reinPrem = origPrem * rate * (lossAmt / limitAmt)
    MsgBox "Reinstatement premium Rs " & Format(reinPrem, "#,##0"), vbInformation, "P163"
End Sub

' ------------------------------------------------------------
' PROJECT P164: Hurricane Wind Damage Function
' LEVEL: Advanced
' WHAT: Damage ratio rises with wind speed cubed pattern.
' WHY: Vulnerability curve concept.
' HOW: Damage = k x (wind - threshold)^3 capped at 100%.
' ------------------------------------------------------------
Public Sub P164_Hurricane_Wind_Damage_Function()
    Dim ws As Worksheet, wind As Long, damage As Double, r As Long
    Set ws = DemoSheet("P164_WindDamage"): ws.Range("A1:B1").Value = Array("Wind mph", "Damage Ratio"): r = 2
    For wind = 50 To 180 Step 10
        If wind <= 50 Then damage = 0 Else damage = 0.0000008 * (wind - 50) ^ 3
        If damage > 1 Then damage = 1 ' Cap at total loss
        ws.Cells(r, 1).Value = wind: ws.Cells(r, 2).Value = Format(damage, "0%"): r = r + 1
    Next wind
End Sub

' ------------------------------------------------------------
' PROJECT P165: Flood Depth Damage Calculator
' LEVEL: Advanced
' WHAT: Damage by water depth in feet.
' WHY: Flood vulnerability pattern.
' HOW: Depth-damage table lookup with interpolation pattern.
' ------------------------------------------------------------
Public Sub P165_Flood_Depth_Damage_Calculator()
    Dim depths As Variant, dmg As Variant, i As Long, ws As Worksheet
    Set ws = DemoSheet("P165_Flood"): depths = Array(0, 1, 2, 4, 6, 10): dmg = Array(0, 0.15, 0.28, 0.45, 0.6, 0.8)
    ws.Range("A1:C1").Value = Array("Depth ft", "Damage %", "Loss on Rs 50L Home")
    For i = 0 To 5
        ws.Cells(i + 2, 1).Value = depths(i): ws.Cells(i + 2, 2).Value = Format(dmg(i), "0%")
        ws.Cells(i + 2, 3).Value = 5000000 * dmg(i)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P166: Earthquake Magnitude Energy
' LEVEL: Advanced
' WHAT: Energy release grows 31.6x per magnitude.
' WHY: Hazard science basics.
' HOW: log10 Energy proportional to 1.5 x magnitude.
' ------------------------------------------------------------
Public Sub P166_Earthquake_Magnitude_Energy()
    Dim m As Double, ws As Worksheet, r As Long
    Set ws = DemoSheet("P166_Quake"): ws.Range("A1:B1").Value = Array("Magnitude", "Relative Energy"): r = 2
    For m = 5 To 9 Step 0.5
        ws.Cells(r, 1).Value = m: ws.Cells(r, 2).Value = Format(10 ^ (1.5 * (m - 5)), "#,##0") & "x vs M5": r = r + 1
    Next m
End Sub

' ------------------------------------------------------------
' PROJECT P167: Climate Scenario Loss Uplift
' LEVEL: Advanced
' WHAT: Applies climate uplift factors to AAL.
' WHY: Climate risk adjustment in CAT models.
' HOW: Future AAL = base AAL x frequency uplift x severity uplift.
' ------------------------------------------------------------
Public Sub P167_Climate_Scenario_Loss_Uplift()
    Dim baseAAL As Double, freqUp As Double, sevUp As Double
    baseAAL = 25000000: freqUp = 1.15: sevUp = 1.1
    MsgBox "Base AAL Rs " & Format(baseAAL, "#,##0") & vbCrLf & _
     "2050 scenario AAL Rs " & Format(baseAAL * freqUp * sevUp, "#,##0"), vbInformation, "P167"
End Sub

' ------------------------------------------------------------
' PROJECT P168: Carbon Footprint Calculator
' LEVEL: Advanced
' WHAT: CO2 from electricity, travel, fuel.
' WHY: ESG reporting basics.
' HOW: Activity x emission factor summed.
' ------------------------------------------------------------
Public Sub P168_Carbon_Footprint_Calculator()
    Dim elec As Double, km As Double, fuel As Double, total As Double
    elec = 1200: km = 8000: fuel = 400 ' kWh, km, litres per year pattern
    total = elec * 0.82 + km * 0.12 + fuel * 2.31 ' kg CO2 factors pattern
    MsgBox "Annual footprint = " & Format(total, "#,##0") & " kg CO2", vbInformation, "P168"
End Sub

' ------------------------------------------------------------
' PROJECT P169: AB Test Significance
' LEVEL: Advanced
' WHAT: Two-proportion z-test for conversion.
' WHY: Product analytics statistics.
' HOW: Compare conversion rates with pooled standard error.
' ------------------------------------------------------------
Public Sub P169_AB_Test_Significance()
    Dim n1 As Long, x1 As Long, n2 As Long, x2 As Long, p1 As Double, p2 As Double, pp As Double, se As Double, z As Double
    n1 = 1000: x1 = 120: n2 = 1000: x2 = 150: p1 = x1 / n1: p2 = x2 / n2
    pp = (x1 + x2) / (n1 + n2): se = Sqr(pp * (1 - pp) * (1 / n1 + 1 / n2)): z = (p2 - p1) / se
    MsgBox "A=" & Format(p1, "0%") & " B=" & Format(p2, "0%") & " z=" & Format(z, "0.00") & _
     IIf(Abs(z) > 1.96, " Significant at 5%", " Not significant"), vbInformation, "P169"
End Sub

' ------------------------------------------------------------
' PROJECT P170: Chi Square Test VBA
' LEVEL: Advanced
' WHAT: Independence test for contingency table.
' WHY: Statistics for categorical data.
' HOW: Chi2 = sum (Observed-Expected)^2/Expected.
' ------------------------------------------------------------
Public Sub P170_Chi_Square_Test_VBA()
    Dim obs As Variant, rowTot(0 To 1) As Double, colTot(0 To 1) As Double, grand As Double
    Dim i As Long, j As Long, expct As Double, chi2 As Double
    obs = Array(Array(40, 60), Array(70, 30)) ' 2x2 table pattern
    For i = 0 To 1: For j = 0 To 1
        rowTot(i) = rowTot(i) + obs(i)(j): colTot(j) = colTot(j) + obs(i)(j): grand = grand + obs(i)(j)
    Next j: Next i
    For i = 0 To 1: For j = 0 To 1
        expct = rowTot(i) * colTot(j) / grand
        chi2 = chi2 + (obs(i)(j) - expct) ^ 2 / expct
    Next j: Next i
    MsgBox "Chi-square = " & Format(chi2, "0.00") & " (critical 3.84 at 5%, df=1)", vbInformation, "P170"
End Sub

' ------------------------------------------------------------
' PROJECT P171: One Way ANOVA VBA
' LEVEL: Advanced
' WHAT: Compares means of 3 groups.
' WHY: Statistics for group differences.
' HOW: F = between-group variance / within-group variance.
' ------------------------------------------------------------
Public Sub P171_One_Way_ANOVA_VBA()
    Dim groups As Variant, i As Long, j As Long, means(0 To 2) As Double, grandMean As Double
    Dim ssb As Double, ssw As Double, fStat As Double
    groups = Array(Array(10, 12, 11, 13), Array(15, 17, 16, 18), Array(11, 10, 12, 11))
    For i = 0 To 2
        For j = 0 To 3: means(i) = means(i) + groups(i)(j): Next j
        means(i) = means(i) / 4: grandMean = grandMean + means(i)
    Next i
    grandMean = grandMean / 3
    For i = 0 To 2
        ssb = ssb + 4 * (means(i) - grandMean) ^ 2
        For j = 0 To 3: ssw = ssw + (groups(i)(j) - means(i)) ^ 2: Next j
    Next i
    fStat = (ssb / 2) / (ssw / 9)
    MsgBox "ANOVA F = " & Format(fStat, "0.00"), vbInformation, "P171"
End Sub

' ------------------------------------------------------------
' PROJECT P172: Correlation Matrix Builder
' LEVEL: Advanced
' WHAT: Pairwise correlation of 3 variables.
' WHY: Risk factor relationship analysis.
' HOW: Use WorksheetFunction.Correl on demo ranges.
' ------------------------------------------------------------
Public Sub P172_Correlation_Matrix_Builder()
    Dim ws As Worksheet
    Set ws = DemoSheet("P172_Corr")
    ws.Range("A1:C1").Value = Array("X", "Y", "Z")
    Dim vals As Variant, r As Long, c As Long
    vals = Array(Array(1, 2, 5), Array(2, 4, 4), Array(3, 5, 3), Array(4, 8, 2), Array(5, 10, 1))
    For r = 0 To 4: For c = 0 To 2: ws.Cells(r + 2, c + 1).Value = vals(r)(c): Next c: Next r
    ws.Range("A8").Value = "Corr X-Y": ws.Range("B8").Value = Format(WorksheetFunction.Correl(ws.Range("A2:A6"), ws.Range("B2:B6")), "0.00")
    ws.Range("A9").Value = "Corr X-Z": ws.Range("B9").Value = Format(WorksheetFunction.Correl(ws.Range("A2:A6"), ws.Range("C2:C6")), "0.00")
    ws.Range("A10").Value = "Corr Y-Z": ws.Range("B10").Value = Format(WorksheetFunction.Correl(ws.Range("B2:B6"), ws.Range("C2:C6")), "0.00")
End Sub

' ------------------------------------------------------------
' PROJECT P173: PCA Power Iteration Pattern
' LEVEL: Advanced
' WHAT: First principal component direction pattern.
' WHY: Dimensionality reduction concept.
' HOW: Repeatedly multiply vector by covariance matrix, normalise.
' ------------------------------------------------------------
Public Sub P173_PCA_Power_Iteration_Pattern()
    Dim v1 As Double, v2 As Double, i As Long, n1 As Double, n2 As Double, norm As Double
    v1 = 1: v2 = 0 ' Start vector
    For i = 1 To 20
        n1 = 4 * v1 + 2 * v2: n2 = 2 * v1 + 3 * v2 ' Covariance matrix [[4,2],[2,3]]
        norm = Sqr(n1 ^ 2 + n2 ^ 2): v1 = n1 / norm: v2 = n2 / norm ' Normalise each step
    Next i
    MsgBox "PC1 direction approx (" & Format(v1, "0.00") & ", " & Format(v2, "0.00") & ")", vbInformation, "P173"
End Sub

' ------------------------------------------------------------
' PROJECT P174: Gradient Descent Optimiser
' LEVEL: Advanced
' WHAT: Minimises quadratic function step by step.
' WHY: ML training foundation.
' HOW: Move opposite gradient with learning rate.
' ------------------------------------------------------------
Public Sub P174_Gradient_Descent_Optimiser()
    Dim x As Double, lr As Double, i As Long, grad As Double
    x = 10: lr = 0.1 ' Start far from minimum of (x-3)^2
    For i = 1 To 50
        grad = 2 * (x - 3) ' Derivative of (x-3)^2
        x = x - lr * grad ' Step downhill
    Next i
    MsgBox "Minimum near x = " & Format(x, "0.000") & " (true minimum 3)", vbInformation, "P174"
End Sub

' ------------------------------------------------------------
' PROJECT P175: Bootstrap Confidence Interval
' LEVEL: Advanced
' WHAT: Resamples data to estimate mean uncertainty.
' WHY: Statistics without formula assumptions.
' HOW: Sample with replacement many times, percentile interval.
' ------------------------------------------------------------
Public Sub P175_Bootstrap_Confidence_Interval()
    Dim data As Variant, means() As Double, i As Long, j As Long, total As Double, ws As Worksheet
    data = Array(12, 15, 11, 18, 14, 16, 13, 17): Randomize
    ReDim means(1 To 1000)
    For i = 1 To 1000
        total = 0
        For j = 1 To 8: total = total + data(Int(Rnd * 8)): Next j ' Random pick with replacement
        means(i) = total / 8
    Next i
    Set ws = DemoSheet("P175_Bootstrap")
    ws.Range("A1").Value = "Bootstrap means generated: 1000. Sort column B in real work for 2.5% and 97.5% percentiles."
    For i = 1 To 1000: ws.Cells(i + 1, 2).Value = means(i): Next i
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

Private Function NormCDF(ByVal x As Double) As Double
    ' Standard normal cumulative distribution using Excel function.
    NormCDF = WorksheetFunction.Norm_S_Dist(x, True)
End Function

Private Function NormPDF(ByVal x As Double) As Double
    ' Standard normal density: exp(-x^2/2) / sqrt(2*pi)
    NormPDF = Exp(-x * x / 2) / Sqr(2 * WorksheetFunction.Pi())
End Function
