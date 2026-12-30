Attribute VB_Name = "modProjectsAdvanced3"
Option Explicit

' ============================================================
' VBA Projects - Advanced (P201-P250)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P201: Vasicek Interest Rate Simulation
' LEVEL: Advanced
' WHAT: Simulates mean-reverting short rates.
' WHY: Bank treasury / ALM scenario generation.
' HOW: Euler steps: dr = a(b-r)dt + sigma*dW, dW from Box-Muller normal.
' ------------------------------------------------------------
Public Sub P201_Vasicek_Interest_Rate_Simulation()
    Dim r As Double, a As Double, b As Double, sig As Double, dt As Double, i As Long, ws As Worksheet
    Set ws = DemoSheet("P201_Vasicek"): r = 0.05: a = 0.3: b = 0.06: sig = 0.01: dt = 1 / 12
    ws.Range("A1:B1").Value = Array("Month", "Short Rate")
    For i = 1 To 36 ' 3 years monthly
        r = r + a * (b - r) * dt + sig * Sqr(dt) * RandN() ' Mean reversion + shock
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = r
    Next i
    ws.Range("B2:B37").NumberFormat = "0.00%"
End Sub

' ------------------------------------------------------------
' PROJECT P202: Hull White Pattern
' LEVEL: Advanced
' WHAT: One-factor Hull-White style rate tree pattern.
' WHY: Fits yield curve exactly in banks (pattern).
' HOW: Shift Vasicek path by theta(t) so model curve matches market.
' ------------------------------------------------------------
Public Sub P202_Hull_White_Pattern()
    Dim market As Variant, model As Variant, i As Long, ws As Worksheet
    Set ws = DemoSheet("P202_HullWhite")
    market = Array(0.04, 0.045, 0.05, 0.055): model = Array(0.038, 0.043, 0.049, 0.053)
    ws.Range("A1:D1").Value = Array("Year", "Market", "Model", "Theta Shift")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = i + 1: ws.Cells(i + 2, 2).Value = market(i)
        ws.Cells(i + 2, 3).Value = model(i): ws.Cells(i + 2, 4).Value = market(i) - model(i) ' Calibration shift
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P203: Heston Stochastic Volatility Pattern
' LEVEL: Advanced
' WHAT: Simulates price with random volatility.
' WHY: Equity derivatives where vol moves with price.
' HOW: Correlated shocks for price and variance, full truncation.
' ------------------------------------------------------------
Public Sub P203_Heston_Stochastic_Volatility_Pattern()
    Dim s As Double, v As Double, i As Long, z1 As Double, z2 As Double, rho As Double, ws As Worksheet
    Set ws = DemoSheet("P203_Heston"): s = 100: v = 0.04: rho = -0.7
    ws.Range("A1:C1").Value = Array("Step", "Price", "Volatility")
    For i = 1 To 52
        z1 = RandN(): z2 = rho * z1 + Sqr(1 - rho * rho) * RandN() ' Correlated shocks
        v = Abs(v + 2 * (0.04 - v) / 52 + 0.3 * Sqr(v / 52) * z2) ' Variance mean-reverts
        s = s * Exp((0.05 - v / 2) / 52 + Sqr(v / 52) * z1)
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = s: ws.Cells(i + 1, 3).Value = Sqr(v)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P204: SABR Volatility Pattern
' LEVEL: Advanced
' WHAT: SABR implied vol approximation (Hagan).
' WHY: Interest-rate options smile modelling.
' HOW: Formula with alpha,beta,rho,nu for strike K.
' ------------------------------------------------------------
Public Sub P204_SABR_Volatility_Pattern()
    Dim f As Double, k As Double, alpha As Double, beta As Double, rho As Double, nu As Double, t As Double, vol As Double
    f = 0.05: k = 0.06: alpha = 0.02: beta = 0.5: rho = -0.3: nu = 0.4: t = 1
    vol = alpha / ((f * k) ^ ((1 - beta) / 2)) * (1 + ((1 - beta) ^ 2 * alpha ^ 2 / (24 * (f * k) ^ (1 - beta)) + rho * beta * nu * alpha / (4 * (f * k) ^ ((1 - beta) / 2)) + (2 - 3 * rho ^ 2) * nu ^ 2 / 24) * t)
    MsgBox "SABR implied vol approx " & Format(vol, "0.00%"), vbInformation, "P204"
End Sub

' ------------------------------------------------------------
' PROJECT P205: Binomial Tree American Option
' LEVEL: Advanced
' WHAT: Prices American put with early exercise.
' WHY: Derivatives desk core skill.
' HOW: Backward induction, max(hold, exercise) each node.
' ------------------------------------------------------------
Public Sub P205_Binomial_Tree_American_Option()
    Dim n As Long, s0 As Double, k As Double, u As Double, d As Double, p As Double, disc As Double, v() As Double, i As Long, j As Long, spot As Double
    n = 50: s0 = 100: k = 105: u = Exp(0.2 * Sqr(1 / n)): d = 1 / u
    p = (Exp(0.05 / n) - d) / (u - d): disc = Exp(-0.05 / n): ReDim v(0 To n)
    For j = 0 To n: v(j) = Application.Max(k - s0 * u ^ j * d ^ (n - j), 0): Next j
    For i = n - 1 To 0 Step -1
        For j = 0 To i
            spot = s0 * u ^ j * d ^ (i - j)
            v(j) = Application.Max(disc * (p * v(j + 1) + (1 - p) * v(j)), k - spot) ' Early exercise check
        Next j
    Next i
    MsgBox "American put price " & Format(v(0), "0.00"), vbInformation, "P205"
End Sub

' ------------------------------------------------------------
' PROJECT P206: Trinomial Tree Option
' LEVEL: Advanced
' WHAT: Three-branch tree option pricing.
' WHY: More stable than binomial for barriers.
' HOW: Up/mid/down probabilities, backward induction.
' ------------------------------------------------------------
Public Sub P206_Trinomial_Tree_Option()
    Dim n As Long, dx As Double, pu As Double, pm As Double, pd As Double, v() As Double, i As Long, j As Long, s As Double
    n = 30: dx = 0.2 * Sqr(3 / n): pu = 1 / 6: pm = 2 / 3: pd = 1 / 6: ReDim v(-n To n)
    For j = -n To n: v(j) = Application.Max(100 * Exp(j * dx) - 100, 0): Next j
    For i = n - 1 To 0 Step -1
        For j = -i To i: v(j) = Exp(-0.05 / n) * (pu * v(j + 1) + pm * v(j) + pd * v(j - 1)): Next j
    Next i
    MsgBox "Trinomial call approx " & Format(v(0), "0.00"), vbInformation, "P206"
End Sub

' ------------------------------------------------------------
' PROJECT P207: Finite Difference PDE Pattern
' LEVEL: Advanced
' WHAT: Explicit FD grid for Black-Scholes PDE.
' WHY: Quant interview favourite.
' HOW: Grid over spot/time, update interior points.
' ------------------------------------------------------------
Public Sub P207_Finite_Difference_PDE_Pattern()
    Dim ns As Long, nt As Long, v() As Double, i As Long, j As Long, ds As Double, dt As Double, s As Double
    ns = 20: nt = 100: ds = 10: dt = 1 / nt: ReDim v(0 To ns)
    For i = 0 To ns: v(i) = Application.Max(i * ds - 100, 0): Next i ' Payoff at expiry
    For j = 1 To nt
        For i = 1 To ns - 1
            s = i * ds
            v(i) = v(i) + dt * (0.5 * 0.04 * s * s * (v(i + 1) - 2 * v(i) + v(i - 1)) / (ds * ds) + 0.05 * s * (v(i + 1) - v(i - 1)) / (2 * ds) - 0.05 * v(i))
        Next i
    Next j
    MsgBox "FD call at S=100 approx " & Format(v(10), "0.00"), vbInformation, "P207"
End Sub

' ------------------------------------------------------------
' PROJECT P208: Antithetic Variate Monte Carlo
' LEVEL: Advanced
' WHAT: Variance reduction using mirrored shocks.
' WHY: Faster accurate MC pricing.
' HOW: Pair Z and -Z, average payoffs.
' ------------------------------------------------------------
Public Sub P208_Antithetic_Variate_Monte_Carlo()
    Dim i As Long, total As Double, s1 As Double, s2 As Double, z As Double, n As Long
    n = 20000
    For i = 1 To n
        z = RandN()
        s1 = 100 * Exp(0.03 + 0.2 * z): s2 = 100 * Exp(0.03 - 0.2 * z) ' Antithetic pair
        total = total + (Application.Max(s1 - 100, 0) + Application.Max(s2 - 100, 0)) / 2
    Next i
    MsgBox "Antithetic MC call " & Format(Exp(-0.05) * total / n, "0.00"), vbInformation, "P208"
End Sub

' ------------------------------------------------------------
' PROJECT P209: Control Variate Monte Carlo
' LEVEL: Advanced
' WHAT: Uses known-mean control to cut variance.
' WHY: Quant variance reduction.
' HOW: Adjust payoff by beta*(control - known mean).
' ------------------------------------------------------------
Public Sub P209_Control_Variate_Monte_Carlo()
    Dim i As Long, total As Double, s As Double, payoff As Double, beta As Double
    beta = 0.6
    For i = 1 To 20000
        s = 100 * Exp(0.03 + 0.2 * RandN())
        payoff = Application.Max(s - 100, 0) - beta * (s - 100 * Exp(0.05)) ' Control = stock, mean known
        total = total + payoff
    Next i
    MsgBox "Control-variate call " & Format(Exp(-0.05) * total / 20000, "0.00"), vbInformation, "P209"
End Sub

' ------------------------------------------------------------
' PROJECT P210: Halton Quasi Random Sequence
' LEVEL: Advanced
' WHAT: Low-discrepancy Halton numbers.
' WHY: Quasi-Monte Carlo convergence.
' HOW: Radical inverse in bases 2 and 3.
' ------------------------------------------------------------
Public Sub P210_Halton_Quasi_Random_Sequence()
    Dim i As Long, ws As Worksheet: Set ws = DemoSheet("P210_Halton")
    ws.Range("A1:C1").Value = Array("i", "Halton base2", "Halton base3")
    For i = 1 To 20
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = Halton(i, 2): ws.Cells(i + 1, 3).Value = Halton(i, 3)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P211: Gaussian Copula Simulation
' LEVEL: Advanced
' WHAT: Correlated defaults/losses via Gaussian copula.
' WHY: Credit portfolio / CAT aggregation.
' HOW: Correlated normals -> uniforms -> thresholds.
' ------------------------------------------------------------
Public Sub P211_Gaussian_Copula_Simulation()
    Dim i As Long, defaults As Long, zc As Double, z1 As Double, z2 As Double, rho As Double, thresh As Double
    rho = 0.3: thresh = -1.64 ' 5% default probability
    For i = 1 To 10000
        zc = RandN(): z1 = Sqr(rho) * zc + Sqr(1 - rho) * RandN(): z2 = Sqr(rho) * zc + Sqr(1 - rho) * RandN()
        If z1 < thresh And z2 < thresh Then defaults = defaults + 1 ' Joint default
    Next i
    MsgBox "Joint default rate " & Format(defaults / 10000, "0.00%") & " (independent would be 0.25%)", vbInformation, "P211"
End Sub

' ------------------------------------------------------------
' PROJECT P212: Student t Copula Pattern
' LEVEL: Advanced
' WHAT: Heavy-tail dependence pattern.
' WHY: Tail dependence in crises.
' HOW: Gaussian copula divided by chi-square factor pattern.
' ------------------------------------------------------------
Public Sub P212_Student_t_Copula_Pattern()
    Dim i As Long, joint As Long, z1 As Double, z2 As Double, w As Double
    For i = 1 To 10000
        z1 = RandN(): z2 = 0.5 * z1 + Sqr(0.75) * RandN()
        w = Sqr((RandN() ^ 2 + RandN() ^ 2 + RandN() ^ 2 + RandN() ^ 2) / 4) ' df=4 scaling
        If z1 / w < -1.64 And z2 / w < -1.64 Then joint = joint + 1
    Next i
    MsgBox "t-copula joint tail rate " & Format(joint / 10000, "0.00%"), vbInformation, "P212"
End Sub

' ------------------------------------------------------------
' PROJECT P213: EVT GPD Tail Fit Pattern
' LEVEL: Advanced
' WHAT: Generalised Pareto tail for extreme losses.
' WHY: CAT / operational risk extremes.
' HOW: Excess over threshold, estimate xi/sigma by moments.
' ------------------------------------------------------------
Public Sub P213_EVT_GPD_Tail_Fit_Pattern()
    Dim losses As Variant, i As Long, thresh As Double, excess As Double, cnt As Long, meanEx As Double, varEx As Double, xi As Double
    losses = Array(5, 8, 12, 20, 35, 60, 90, 150, 300, 800): thresh = 20
    For i = 0 To UBound(losses)
        If losses(i) > thresh Then excess = excess + losses(i) - thresh: cnt = cnt + 1
    Next i
    meanEx = excess / cnt: xi = 0.25 ' Illustrative shape; MLE in production
    MsgBox "Exceedances " & cnt & ", mean excess " & Format(meanEx, "0") & ", xi pattern " & xi, vbInformation, "P213"
End Sub

' ------------------------------------------------------------
' PROJECT P214: Peaks Over Threshold Return Level
' LEVEL: Advanced
' WHAT: 100-year return level from GPD.
' WHY: Reinsurance PML estimation.
' HOW: Return level formula with exceedance rate.
' ------------------------------------------------------------
Public Sub P214_Peaks_Over_Threshold_Return_Level()
    Dim u As Double, sigma As Double, xi As Double, lambda As Double, m As Double, rl As Double
    u = 20: sigma = 40: xi = 0.25: lambda = 0.6: m = 100
    rl = u + sigma / xi * ((m * lambda) ^ xi - 1)
    MsgBox "100-year return level approx " & Format(rl, "#,##0"), vbInformation, "P214"
End Sub

' ------------------------------------------------------------
' PROJECT P215: Panjer Recursion Aggregate Loss
' LEVEL: Advanced
' WHAT: Aggregate loss distribution by Panjer recursion.
' WHY: Actuarial CS2 core, CAT aggregate.
' HOW: Compound Poisson recursion g(x).
' ------------------------------------------------------------
Public Sub P215_Panjer_Recursion_Aggregate_Loss()
    Dim lambda As Double, sev As Variant, g() As Double, x As Long, y As Long, s As Double, ws As Worksheet
    lambda = 2: sev = Array(0, 0.5, 0.3, 0.2): ReDim g(0 To 12): g(0) = Exp(-lambda * (1 - sev(0)))
    Set ws = DemoSheet("P215_Panjer"): ws.Range("A1:B1").Value = Array("Aggregate", "Probability")
    For x = 1 To 12
        s = 0
        For y = 1 To Application.Min(x, 3): s = s + y * sev(y) * g(x - y): Next y
        g(x) = lambda / x * s
    Next x
    For x = 0 To 12: ws.Cells(x + 2, 1).Value = x: ws.Cells(x + 2, 2).Value = g(x): Next x
End Sub

' ------------------------------------------------------------
' PROJECT P216: Compound Poisson Simulation
' LEVEL: Advanced
' WHAT: Frequency x severity aggregate simulation.
' WHY: Insurance loss modelling.
' HOW: Poisson count via Knuth, lognormal severity.
' ------------------------------------------------------------
Public Sub P216_Compound_Poisson_Simulation()
    Dim i As Long, j As Long, n As Long, total As Double, agg As Double, l As Double, p As Double
    For i = 1 To 5000
        l = Exp(-3): p = 1: n = 0
        Do: n = n + 1: p = p * Rnd: Loop While p > l
        n = n - 1: agg = 0
        For j = 1 To n: agg = agg + Exp(10 + 1.2 * RandN()): Next j ' Lognormal claims
        total = total + agg
    Next i
    MsgBox "Mean aggregate loss " & Format(total / 5000, "#,##0"), vbInformation, "P216"
End Sub

' ------------------------------------------------------------
' PROJECT P217: Ruin Probability Simulation
' LEVEL: Advanced
' WHAT: Insurer ruin over 10 years simulation.
' WHY: Actuarial solvency intuition.
' HOW: Surplus process U(t)=u+ct-claims.
' ------------------------------------------------------------
Public Sub P217_Ruin_Probability_Simulation()
    Dim trial As Long, yr As Long, surplus As Double, ruins As Long, claims As Double
    For trial = 1 To 2000
        surplus = 500000
        For yr = 1 To 10
            claims = Exp(12.5 + 0.8 * RandN()) ' Annual aggregate claims
            surplus = surplus + 400000 - claims ' Premium minus claims
            If surplus < 0 Then ruins = ruins + 1: Exit For
        Next yr
    Next trial
    MsgBox "Ruin probability " & Format(ruins / 2000, "0.0%"), vbInformation, "P217"
End Sub

' ------------------------------------------------------------
' PROJECT P218: Buhlmann Credibility
' LEVEL: Advanced
' WHAT: Credibility premium Z*experience+(1-Z)*manual.
' WHY: Pricing small portfolios.
' HOW: Z = n/(n+k).
' ------------------------------------------------------------
Public Sub P218_Buhlmann_Credibility()
    Dim n As Double, k As Double, z As Double, prem As Double
    n = 200: k = 80: z = n / (n + k)
    prem = z * 12000 + (1 - z) * 10000
    MsgBox "Z=" & Format(z, "0.00") & " credibility premium Rs " & Format(prem, "#,##0"), vbInformation, "P218"
End Sub

' ------------------------------------------------------------
' PROJECT P219: GLM Poisson IRLS Pattern
' LEVEL: Advanced
' WHAT: Poisson GLM one IRLS iteration pattern.
' WHY: Insurance frequency pricing.
' HOW: Working response and weights update.
' ------------------------------------------------------------
Public Sub P219_GLM_Poisson_IRLS_Pattern()
    Dim y As Variant, mu As Variant, i As Long, ws As Worksheet
    y = Array(2, 5, 3, 8, 4): mu = Array(3, 4, 4, 6, 5): Set ws = DemoSheet("P219_GLM")
    ws.Range("A1:D1").Value = Array("y", "mu", "Weight=mu", "Working z")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = y(i): ws.Cells(i + 2, 2).Value = mu(i)
        ws.Cells(i + 2, 3).Value = mu(i)
        ws.Cells(i + 2, 4).Value = Log(mu(i)) + (y(i) - mu(i)) / mu(i) ' IRLS working response
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P220: Tweedie Pricing Pattern
' LEVEL: Advanced
' WHAT: Pure premium = frequency x severity (Tweedie).
' WHY: Motor/property pricing.
' HOW: Compound Poisson-gamma mean mu, variance phi*mu^p.
' ------------------------------------------------------------
Public Sub P220_Tweedie_Pricing_Pattern()
    Dim mu As Double, phi As Double, p As Double
    mu = 8500: phi = 120: p = 1.6
    MsgBox "Pure premium Rs " & Format(mu, "#,##0") & ", SD " & Format(Sqr(phi * mu ^ p), "#,##0"), vbInformation, "P220"
End Sub

' ------------------------------------------------------------
' PROJECT P221: Kaplan Meier Survival
' LEVEL: Advanced
' WHAT: Survival curve estimator.
' WHY: Credit / lapse / survival analysis.
' HOW: Product of (1 - d/n) at each event time.
' ------------------------------------------------------------
Public Sub P221_Kaplan_Meier_Survival()
    Dim atRisk As Variant, deaths As Variant, i As Long, surv As Double, ws As Worksheet
    atRisk = Array(100, 95, 88, 80, 70): deaths = Array(5, 7, 8, 10, 12): surv = 1
    Set ws = DemoSheet("P221_KM"): ws.Range("A1:B1").Value = Array("Time", "Survival")
    For i = 0 To 4
        surv = surv * (1 - deaths(i) / atRisk(i))
        ws.Cells(i + 2, 1).Value = i + 1: ws.Cells(i + 2, 2).Value = surv
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P222: Cox Proportional Hazards Pattern
' LEVEL: Advanced
' WHAT: Hazard ratio from Cox model pattern.
' WHY: Risk factor effect on default/lapse.
' HOW: HR = exp(beta*x).
' ------------------------------------------------------------
Public Sub P222_Cox_Proportional_Hazards_Pattern()
    Dim beta As Double, x As Double
    beta = 0.45: x = 1 ' e.g. high LTV flag
    MsgBox "Hazard ratio " & Format(Exp(beta * x), "0.00") & "x baseline hazard", vbInformation, "P222"
End Sub

' ------------------------------------------------------------
' PROJECT P223: Markov Chain Credit Migration
' LEVEL: Advanced
' WHAT: Rating migration matrix power.
' WHY: Credit portfolio forecasting.
' HOW: Vector x matrix repeated years.
' ------------------------------------------------------------
Public Sub P223_Markov_Chain_Credit_Migration()
    Dim v As Variant, i As Long, a As Double, b As Double, d As Double, ws As Worksheet
    a = 0.9: b = 0.08: d = 0.02: v = Array(1, 0, 0): Set ws = DemoSheet("P223_Markov")
    ws.Range("A1:D1").Value = Array("Year", "Good", "Watch", "Default")
    For i = 1 To 5
        v = Array(v(0) * a, v(0) * b + v(1) * 0.85, v(0) * d + v(1) * 0.15 + v(2))
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = v(0)
        ws.Cells(i + 1, 3).Value = v(1): ws.Cells(i + 1, 4).Value = v(2)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P224: Merton Structural Default
' LEVEL: Advanced
' WHAT: Default probability from asset value model.
' WHY: Corporate credit risk.
' HOW: Distance to default, PD=N(-DD).
' ------------------------------------------------------------
Public Sub P224_Merton_Structural_Default()
    Dim v As Double, debt As Double, sig As Double, mu As Double, dd As Double, pd As Double
    v = 120: debt = 80: sig = 0.25: mu = 0.08
    dd = (Log(v / debt) + (mu - sig * sig / 2)) / sig
    pd = NormCDF(-dd)
    MsgBox "DD " & Format(dd, "0.00") & ", PD " & Format(pd, "0.00%"), vbInformation, "P224"
End Sub

' ------------------------------------------------------------
' PROJECT P225: CDS Pricing Pattern
' LEVEL: Advanced
' WHAT: CDS spread from hazard rate pattern.
' WHY: Credit derivatives.
' HOW: Spread approx hazard x (1-recovery).
' ------------------------------------------------------------
Public Sub P225_CDS_Pricing_Pattern()
    Dim hazard As Double, recovery As Double
    hazard = 0.02: recovery = 0.4
    MsgBox "CDS spread approx " & Format(hazard * (1 - recovery) * 10000, "0") & " bps", vbInformation, "P225"
End Sub

' ------------------------------------------------------------
' PROJECT P226: Interest Rate Swap Pricing
' LEVEL: Advanced
' WHAT: Fixed vs floating leg valuation.
' WHY: Bank treasury derivatives.
' HOW: Fixed leg PV vs par floating leg.
' ------------------------------------------------------------
Public Sub P226_Interest_Rate_Swap_Pricing()
    Dim notional As Double, fixedRate As Double, i As Long, df As Double, fixedPV As Double, floatPV As Double
    notional = 10000000: fixedRate = 0.06
    For i = 1 To 5
        df = 1 / (1.055 ^ i): fixedPV = fixedPV + notional * fixedRate * df
    Next i
    floatPV = notional * (1 - 1 / (1.055 ^ 5)) ' Par floating leg
    MsgBox "Swap value to fixed payer Rs " & Format(floatPV - fixedPV, "#,##0"), vbInformation, "P226"
End Sub

' ------------------------------------------------------------
' PROJECT P227: Swaption Black Formula
' LEVEL: Advanced
' WHAT: Payer swaption Black-76 price.
' WHY: Rates options desk.
' HOW: Black formula on forward swap rate.
' ------------------------------------------------------------
Public Sub P227_Swaption_Black_Formula()
    Dim f As Double, k As Double, vol As Double, t As Double, annuity As Double, d1 As Double, d2 As Double, price As Double
    f = 0.06: k = 0.06: vol = 0.2: t = 1: annuity = 4.3
    d1 = (Log(f / k) + vol * vol * t / 2) / (vol * Sqr(t)): d2 = d1 - vol * Sqr(t)
    price = annuity * (f * NormCDF(d1) - k * NormCDF(d2)) * 10000000
    MsgBox "Swaption price Rs " & Format(price, "#,##0"), vbInformation, "P227"
End Sub

' ------------------------------------------------------------
' PROJECT P228: Cap Floor Pricing Pattern
' LEVEL: Advanced
' WHAT: Interest rate cap as strip of caplets.
' WHY: Borrower rate protection.
' HOW: Sum Black caplets each period.
' ------------------------------------------------------------
Public Sub P228_Cap_Floor_Pricing_Pattern()
    Dim i As Long, total As Double, f As Double, k As Double, d1 As Double, d2 As Double
    k = 0.07
    For i = 1 To 5
        f = 0.055 + i * 0.004
        d1 = (Log(f / k) + 0.02) / 0.2: d2 = d1 - 0.2
        total = total + (f * NormCDF(d1) - k * NormCDF(d2)) / (1.055 ^ i)
    Next i
    MsgBox "Cap value per Rs1cr approx Rs " & Format(total * 10000000, "#,##0"), vbInformation, "P228"
End Sub

' ------------------------------------------------------------
' PROJECT P229: FX Option Garman Kohlhagen
' LEVEL: Advanced
' WHAT: FX call with two interest rates.
' WHY: FX derivatives.
' HOW: Black-Scholes with foreign rate as dividend yield.
' ------------------------------------------------------------
Public Sub P229_FX_Option_Garman_Kohlhagen()
    Dim s As Double, k As Double, rd As Double, rf As Double, vol As Double, d1 As Double, d2 As Double, price As Double
    s = 83: k = 85: rd = 0.065: rf = 0.04: vol = 0.06
    d1 = (Log(s / k) + (rd - rf + vol * vol / 2)) / vol: d2 = d1 - vol
    price = s * Exp(-rf) * NormCDF(d1) - k * Exp(-rd) * NormCDF(d2)
    MsgBox "USDINR call premium Rs " & Format(price, "0.00"), vbInformation, "P229"
End Sub

' ------------------------------------------------------------
' PROJECT P230: Barrier Option Monte Carlo
' LEVEL: Advanced
' WHAT: Down-and-out call simulation.
' WHY: Exotic options.
' HOW: Knock out if path crosses barrier.
' ------------------------------------------------------------
Public Sub P230_Barrier_Option_Monte_Carlo()
    Dim i As Long, j As Long, s As Double, total As Double, alive As Boolean
    For i = 1 To 5000
        s = 100: alive = True
        For j = 1 To 52
            s = s * Exp(0.03 / 52 + 0.2 * RandN() / Sqr(52))
            If s < 85 Then alive = False: Exit For
        Next j
        If alive Then total = total + Application.Max(s - 100, 0)
    Next i
    MsgBox "Down-out call " & Format(Exp(-0.05) * total / 5000, "0.00"), vbInformation, "P230"
End Sub

' ------------------------------------------------------------
' PROJECT P231: Asian Option Monte Carlo
' LEVEL: Advanced
' WHAT: Average-price Asian call.
' WHY: Commodity/FX hedging.
' HOW: Payoff on average of path.
' ------------------------------------------------------------
Public Sub P231_Asian_Option_Monte_Carlo()
    Dim i As Long, j As Long, s As Double, avg As Double, total As Double
    For i = 1 To 5000
        s = 100: avg = 0
        For j = 1 To 12
            s = s * Exp(0.03 / 12 + 0.2 * RandN() / Sqr(12)): avg = avg + s
        Next j
        total = total + Application.Max(avg / 12 - 100, 0)
    Next i
    MsgBox "Asian call " & Format(Exp(-0.05) * total / 5000, "0.00"), vbInformation, "P231"
End Sub

' ------------------------------------------------------------
' PROJECT P232: Lookback And Digital Options
' LEVEL: Advanced
' WHAT: Lookback max payoff and digital binary.
' WHY: Exotics intuition.
' HOW: Track max; digital pays fixed if ITM.
' ------------------------------------------------------------
Public Sub P232_Lookback_And_Digital_Options()
    Dim i As Long, j As Long, s As Double, mx As Double, lb As Double, dig As Double
    For i = 1 To 5000
        s = 100: mx = 100
        For j = 1 To 52
            s = s * Exp(0.03 / 52 + 0.2 * RandN() / Sqr(52)): If s > mx Then mx = s
        Next j
        lb = lb + (mx - 100): If s > 100 Then dig = dig + 10
    Next i
    MsgBox "Lookback " & Format(Exp(-0.05) * lb / 5000, "0.00") & ", Digital(10) " & Format(Exp(-0.05) * dig / 5000, "0.00"), vbInformation, "P232"
End Sub

' ------------------------------------------------------------
' PROJECT P233: Basket Rainbow Option Pattern
' LEVEL: Advanced
' WHAT: Best-of two assets payoff simulation.
' WHY: Multi-asset exotics.
' HOW: Correlated assets, payoff on max.
' ------------------------------------------------------------
Public Sub P233_Basket_Rainbow_Option_Pattern()
    Dim i As Long, s1 As Double, s2 As Double, z1 As Double, z2 As Double, total As Double
    For i = 1 To 10000
        z1 = RandN(): z2 = 0.6 * z1 + 0.8 * RandN()
        s1 = 100 * Exp(0.03 + 0.2 * z1): s2 = 100 * Exp(0.03 + 0.25 * z2)
        total = total + Application.Max(Application.Max(s1, s2) - 100, 0)
    Next i
    MsgBox "Best-of call " & Format(Exp(-0.05) * total / 10000, "0.00"), vbInformation, "P233"
End Sub

' ------------------------------------------------------------
' PROJECT P234: Volatility Smile Fitting
' LEVEL: Advanced
' WHAT: Quadratic smile fit to implied vols.
' WHY: Options market making.
' HOW: Fit vol = a + b*m + c*m^2 pattern table.
' ------------------------------------------------------------
Public Sub P234_Volatility_Smile_Fitting()
    Dim m As Variant, i As Long, ws As Worksheet: Set ws = DemoSheet("P234_Smile")
    m = Array(-0.2, -0.1, 0, 0.1, 0.2)
    ws.Range("A1:B1").Value = Array("Moneyness", "Fitted Vol")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = m(i)
        ws.Cells(i + 2, 2).Value = 0.2 - 0.15 * m(i) + 0.8 * m(i) * m(i) ' Smile curve
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P235: Implied Volatility Newton
' LEVEL: Advanced
' WHAT: Solve implied vol by Newton-Raphson.
' WHY: Every options desk daily task.
' HOW: Iterate vol -= (price-target)/vega.
' ------------------------------------------------------------
Public Sub P235_Implied_Volatility_Newton()
    Dim vol As Double, target As Double, i As Long, price As Double, vega As Double, d1 As Double, d2 As Double
    vol = 0.3: target = 10.45
    For i = 1 To 20
        d1 = (0.05 + vol * vol / 2) / vol: d2 = d1 - vol
        price = 100 * NormCDF(d1) - 100 * Exp(-0.05) * NormCDF(d2)
        vega = 100 * NormPDF(d1) ' Per 1.00 vol
        vol = vol - (price - target) / vega
    Next i
    MsgBox "Implied vol " & Format(vol, "0.00%"), vbInformation, "P235"
End Sub

' ------------------------------------------------------------
' PROJECT P236: Greeks Finite Difference
' LEVEL: Advanced
' WHAT: Delta/gamma/vega by bump-and-reprice.
' WHY: Risk management of options book.
' HOW: Bump spot/vol, reprice Black-Scholes.
' ------------------------------------------------------------
Public Sub P236_Greeks_Finite_Difference()
    Dim base As Double, up As Double, dn As Double
    base = BSCall(100, 100, 0.05, 0.2): up = BSCall(101, 100, 0.05, 0.2): dn = BSCall(99, 100, 0.05, 0.2)
    MsgBox "Delta " & Format((up - dn) / 2, "0.000") & ", Gamma " & Format(up - 2 * base + dn, "0.0000") & _
           ", Vega/1% " & Format(BSCall(100, 100, 0.05, 0.21) - base, "0.000"), vbInformation, "P236"
End Sub

' ------------------------------------------------------------
' PROJECT P237: Delta Hedging Simulation
' LEVEL: Advanced
' WHAT: Hedge option with stock rebalancing.
' WHY: Shows hedging error from discrete steps.
' HOW: Weekly delta hedge P&L.
' ------------------------------------------------------------
Public Sub P237_Delta_Hedging_Simulation()
    Dim s As Double, shares As Double, cash As Double, i As Long, delta As Double, newDelta As Double
    s = 100: cash = BSCall(100, 100, 0.05, 0.2) ' Sell option, receive premium
    delta = NormCDF((0.05 + 0.02) / 0.2): shares = delta: cash = cash - shares * s
    For i = 1 To 51
        s = s * Exp(0.03 / 52 + 0.2 * RandN() / Sqr(52))
        newDelta = NormCDF((Log(s / 100) + 0.07 * (52 - i) / 52) / (0.2 * Sqr((52 - i) / 52)))
        cash = cash - (newDelta - shares) * s: shares = newDelta
    Next i
    s = s * Exp(0.03 / 52 + 0.2 * RandN() / Sqr(52))
    cash = cash + shares * s - Application.Max(s - 100, 0)
    MsgBox "Hedging P&L (one path) " & Format(cash, "0.00"), vbInformation, "P237"
End Sub

' ------------------------------------------------------------
' PROJECT P238: ALM Cashflow Matching
' LEVEL: Advanced
' WHAT: Match asset cashflows to liabilities.
' WHY: Insurance/bank ALM.
' HOW: Compare PV and duration gap.
' ------------------------------------------------------------
Public Sub P238_ALM_Cashflow_Matching()
    Dim liab As Variant, asset As Variant, i As Long, pvL As Double, pvA As Double, durL As Double, durA As Double
    liab = Array(100, 100, 100, 1100): asset = Array(90, 95, 105, 1120)
    For i = 0 To 3
        pvL = pvL + liab(i) / (1.06 ^ (i + 1)): pvA = pvA + asset(i) / (1.06 ^ (i + 1))
        durL = durL + (i + 1) * liab(i) / (1.06 ^ (i + 1)): durA = durA + (i + 1) * asset(i) / (1.06 ^ (i + 1))
    Next i
    MsgBox "PV gap " & Format(pvA - pvL, "0") & ", Duration L " & Format(durL / pvL, "0.00") & " A " & Format(durA / pvA, "0.00"), vbInformation, "P238"
End Sub

' ------------------------------------------------------------
' PROJECT P239: DV01 Key Rate Duration
' LEVEL: Advanced
' WHAT: DV01 and key-rate sensitivities.
' WHY: Rates risk reporting.
' HOW: Bump curve 1bp parallel and per tenor.
' ------------------------------------------------------------
Public Sub P239_DV01_Key_Rate_Duration()
    Dim cf As Variant, i As Long, pv As Double, pvUp As Double
    cf = Array(6, 6, 6, 6, 106)
    For i = 0 To 4
        pv = pv + cf(i) / (1.06 ^ (i + 1)): pvUp = pvUp + cf(i) / (1.0601 ^ (i + 1))
    Next i
    MsgBox "Bond PV " & Format(pv, "0.00") & ", DV01 " & Format(pv - pvUp, "0.0000") & " per 100 face", vbInformation, "P239"
End Sub

' ------------------------------------------------------------
' PROJECT P240: OAS Pattern
' LEVEL: Advanced
' WHAT: Option-adjusted spread pattern.
' WHY: MBS/callable bond valuation.
' HOW: Spread over curve after option cost pattern.
' ------------------------------------------------------------
Public Sub P240_OAS_Pattern()
    Dim zSpread As Double, optionCostBps As Double
    zSpread = 180: optionCostBps = 65
    MsgBox "OAS approx " & (zSpread - optionCostBps) & " bps (Z-spread minus option cost)", vbInformation, "P240"
End Sub

' ------------------------------------------------------------
' PROJECT P241: CLO Waterfall Pattern
' LEVEL: Advanced
' WHAT: Tranche waterfall cash allocation.
' WHY: Structured credit.
' HOW: Senior paid first, equity last.
' ------------------------------------------------------------
Public Sub P241_CLO_Waterfall_Pattern()
    Dim cash As Double, senior As Double, mezz As Double, equity As Double
    cash = 100: senior = Application.Min(cash, 70): cash = cash - senior
    mezz = Application.Min(cash, 20): cash = cash - mezz: equity = cash
    MsgBox "Senior " & senior & ", Mezz " & mezz & ", Equity " & equity, vbInformation, "P241"
End Sub

' ------------------------------------------------------------
' PROJECT P242: Securitisation Tranche Loss
' LEVEL: Advanced
' WHAT: Tranche loss from pool loss attachment/detachment.
' WHY: ABS/CDO analysis.
' HOW: Loss = clamp(pool-attach)/(detach-attach).
' ------------------------------------------------------------
Public Sub P242_Securitisation_Tranche_Loss()
    Dim poolLoss As Double, attach As Double, detach As Double, trancheLoss As Double
    poolLoss = 0.12: attach = 0.05: detach = 0.15
    trancheLoss = Application.Max(0, Application.Min(poolLoss, detach) - attach) / (detach - attach)
    MsgBox "Mezz tranche loss " & Format(trancheLoss, "0%"), vbInformation, "P242"
End Sub

' ------------------------------------------------------------
' PROJECT P243: IRRBB EVE NII Shock
' LEVEL: Advanced
' WHAT: Interest rate risk in banking book shocks.
' WHY: Bank risk regulatory.
' HOW: EVE change = -duration x shock x PV; NII gap.
' ------------------------------------------------------------
Public Sub P243_IRRBB_EVE_NII_Shock()
    Dim pvAssets As Double, durA As Double, pvLiab As Double, durL As Double, shock As Double, eveChange As Double
    pvAssets = 10000: durA = 3.5: pvLiab = 9200: durL = 1.2: shock = 0.02
    eveChange = -durA * shock * pvAssets + durL * shock * pvLiab
    MsgBox "EVE change +200bp shock Rs cr " & Format(eveChange, "#,##0"), vbInformation, "P243"
End Sub

' ------------------------------------------------------------
' PROJECT P244: RAROC Economic Capital
' LEVEL: Advanced
' WHAT: Risk-adjusted return on capital.
' WHY: Bank business line decisions.
' HOW: RAROC=(revenue-cost-EL)/economic capital.
' ------------------------------------------------------------
Public Sub P244_RAROC_Economic_Capital()
    Dim raroc As Double
    raroc = (500 - 200 - 60) / 1500
    MsgBox "RAROC " & Format(raroc, "0.0%") & " vs hurdle 15%: " & IIf(raroc > 0.15, "Creates value", "Destroys value"), vbInformation, "P244"
End Sub

' ------------------------------------------------------------
' PROJECT P245: Euler Capital Allocation
' LEVEL: Advanced
' WHAT: Allocate capital by marginal contribution.
' WHY: Diversification benefit sharing.
' HOW: Component = weight x marginal VaR pattern.
' ------------------------------------------------------------
Public Sub P245_Euler_Capital_Allocation()
    Dim standalone As Variant, component As Variant, i As Long, ws As Worksheet
    standalone = Array(100, 80, 60): component = Array(78, 62, 45)
    Set ws = DemoSheet("P245_Euler"): ws.Range("A1:C1").Value = Array("Unit", "Standalone", "Allocated")
    For i = 0 To 2
        ws.Cells(i + 2, 1).Value = "Unit " & i + 1: ws.Cells(i + 2, 2).Value = standalone(i): ws.Cells(i + 2, 3).Value = component(i)
    Next i
    ws.Range("A6").Value = "Diversification benefit = " & (240 - 185)
End Sub

' ------------------------------------------------------------
' PROJECT P246: Expected Shortfall Backtest
' LEVEL: Advanced
' WHAT: ES/TVaR from loss array.
' WHY: Basel market risk.
' HOW: Average losses beyond 97.5% VaR.
' ------------------------------------------------------------
Public Sub P246_Expected_Shortfall_Backtest()
    Dim losses() As Double, i As Long, tmp As Double, j As Long, es As Double, cnt As Long
    ReDim losses(1 To 1000)
    For i = 1 To 1000: losses(i) = -100 * (0.0005 + 0.01 * RandN()): Next i ' Loss positive = bad
    For i = 1 To 999: For j = i + 1 To 1000
        If losses(j) < losses(i) Then tmp = losses(i): losses(i) = losses(j): losses(j) = tmp
    Next j: Next i
    For i = 976 To 1000: es = es + losses(i): cnt = cnt + 1: Next i
    MsgBox "97.5% VaR " & Format(losses(975), "0.00") & ", ES " & Format(es / cnt, "0.00"), vbInformation, "P246"
End Sub

' ------------------------------------------------------------
' PROJECT P247: Kupiec VaR Backtest
' LEVEL: Advanced
' WHAT: Tests VaR exception rate.
' WHY: Model validation.
' HOW: Likelihood ratio statistic.
' ------------------------------------------------------------
Public Sub P247_Kupiec_VaR_Backtest()
    Dim n As Long, x As Long, p As Double, lr As Double
    n = 250: x = 8: p = 0.01
    lr = -2 * Log(((1 - p) ^ (n - x) * p ^ x) / ((1 - x / n) ^ (n - x) * (x / n) ^ x))
    MsgBox "Exceptions " & x & "/" & n & ", Kupiec LR " & Format(lr, "0.00") & " (crit 3.84)", vbInformation, "P247"
End Sub

' ------------------------------------------------------------
' PROJECT P248: GARCH Volatility Forecast
' LEVEL: Advanced
' WHAT: GARCH(1,1) variance recursion.
' WHY: Volatility forecasting.
' HOW: sigma2 = omega + alpha*e2 + beta*sigma2.
' ------------------------------------------------------------
Public Sub P248_GARCH_Volatility_Forecast()
    Dim var As Double, i As Long, e As Double, ws As Worksheet
    var = 0.0004: Set ws = DemoSheet("P248_GARCH"): ws.Range("A1:B1").Value = Array("Day", "Vol %")
    For i = 1 To 30
        e = Sqr(var) * RandN()
        var = 0.000002 + 0.08 * e * e + 0.9 * var
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = Sqr(var) * Sqr(252)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P249: Kalman Filter Tracker
' LEVEL: Advanced
' WHAT: Tracks hidden state from noisy observations.
' WHY: Signal extraction / tracking.
' HOW: Predict-update with Kalman gain.
' ------------------------------------------------------------
Public Sub P249_Kalman_Filter_Tracker()
    Dim x As Double, p As Double, i As Long, obs As Double, k As Double, ws As Worksheet
    x = 100: p = 1: Set ws = DemoSheet("P249_Kalman"): ws.Range("A1:C1").Value = Array("t", "Observed", "Filtered")
    For i = 1 To 30
        obs = 100 + i * 0.5 + 3 * RandN() ' True trend + noise
        p = p + 0.1: k = p / (p + 9): x = x + 0.5 + k * (obs - (x + 0.5)): p = (1 - k) * p
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = obs: ws.Cells(i + 1, 3).Value = x
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P250: Bayesian Beta Binomial Update
' LEVEL: Advanced
' WHAT: Posterior default rate updating.
' WHY: Credit / CAT frequency learning.
' HOW: Beta prior + data = Beta posterior mean.
' ------------------------------------------------------------
Public Sub P250_Bayesian_Beta_Binomial_Update()
    Dim a0 As Double, b0 As Double, defaults As Double, total As Double, postMean As Double
    a0 = 2: b0 = 98: defaults = 8: total = 200 ' Prior 2%, observed 4%
    postMean = (a0 + defaults) / (a0 + b0 + total)
    MsgBox "Posterior PD " & Format(postMean, "0.00%"), vbInformation, "P250"
End Sub


' ---------- Helpers used by projects in this module ----------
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

Private Function RandN() As Double
    ' WHAT: standard normal random number by Box-Muller. WHY: VBA has only uniform Rnd.
    Dim u1 As Double, u2 As Double
    u1 = Rnd: If u1 = 0 Then u1 = 0.000001
    u2 = Rnd
    RandN = Sqr(-2 * Log(u1)) * Cos(6.283185307 * u2)
End Function

Private Function NormCDF(ByVal x As Double) As Double
    ' WHAT: standard normal cumulative probability.
    NormCDF = Application.NormSDist(x)
End Function

Private Function NormPDF(ByVal x As Double) As Double
    ' WHAT: standard normal density.
    NormPDF = Exp(-x * x / 2) / Sqr(2 * 3.14159265358979)
End Function

Private Function BSCall(ByVal s As Double, ByVal k As Double, ByVal r As Double, ByVal vol As Double) As Double
    ' WHAT: Black-Scholes call, T=1 year.
    Dim d1 As Double, d2 As Double
    d1 = (Log(s / k) + r + vol * vol / 2) / vol: d2 = d1 - vol
    BSCall = s * NormCDF(d1) - k * Exp(-r) * NormCDF(d2)
End Function

Private Function Halton(ByVal index As Long, ByVal base As Long) As Double
    ' WHAT: Halton radical inverse sequence value.
    Dim f As Double, result As Double, i As Long
    f = 1: i = index
    Do While i > 0
        f = f / base: result = result + f * (i Mod base): i = i \ base
    Loop
    Halton = result
End Function

Private Sub QuickSortArr(ByRef a As Variant, ByVal lo As Long, ByVal hi As Long)
    ' WHAT: recursive quicksort helper for P270.
    Dim i As Long, j As Long, pivot As Double, tmp As Double
    If lo >= hi Then Exit Sub
    pivot = a((lo + hi) \ 2): i = lo: j = hi
    Do While i <= j
        Do While a(i) < pivot: i = i + 1: Loop
        Do While a(j) > pivot: j = j - 1: Loop
        If i <= j Then tmp = a(i): a(i) = a(j): a(j) = tmp: i = i + 1: j = j - 1
    Loop
    QuickSortArr a, lo, j
    QuickSortArr a, i, hi
End Sub

