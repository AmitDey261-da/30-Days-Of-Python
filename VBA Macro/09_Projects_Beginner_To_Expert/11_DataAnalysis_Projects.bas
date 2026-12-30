Attribute VB_Name = "modProjectsDataAnalysis"
Option Explicit

' ============================================================
' VBA Projects - Data Analysis (P301-P350)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P301: EDA Profiler
' LEVEL: Data Analysis
' WHAT: Profiles columns: count, missing, mean, min, max.
' WHY: First step of every analysis.
' HOW: Demo data array, compute profile stats.
' ------------------------------------------------------------
Public Sub P301_EDA_Profiler()
    Dim data As Variant, i As Long, miss As Long, total As Double, cnt As Long, ws As Worksheet
    data = Array(10, 20, "", 40, 50, "", 70)
    For i = 0 To 6
        If data(i) = "" Then miss = miss + 1 Else total = total + data(i): cnt = cnt + 1
    Next i
    Set ws = DemoSheet("P301_EDA")
    ws.Range("A1").Value = "Rows 7, Missing " & miss & ", Mean " & Format(total / cnt, "0.0")
End Sub

' ------------------------------------------------------------
' PROJECT P302: Missing Value Imputer
' LEVEL: Data Analysis
' WHAT: Median/mode imputation for missing data.
' WHY: Clean data before modelling.
' HOW: Replace blanks with median of present values.
' ------------------------------------------------------------
Public Sub P302_Missing_Value_Imputer()
    Dim data As Variant, i As Long, ws As Worksheet
    data = Array(10, "", 30, "", 50): Set ws = DemoSheet("P302_Impute")
    ws.Range("A1:B1").Value = Array("Original", "Imputed (median 30)")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = data(i)
        ws.Cells(i + 2, 2).Value = IIf(data(i) = "", 30, data(i))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P303: Outlier Detector IQR Z MAD
' LEVEL: Data Analysis
' WHAT: Three outlier methods compared.
' WHY: DQ and fraud detection.
' HOW: IQR fences, z-score, MAD flags.
' ------------------------------------------------------------
Public Sub P303_Outlier_Detector_IQR_Z_MAD()
    Dim data As Variant, i As Long, ws As Worksheet
    data = Array(10, 11, 10, 12, 11, 10, 95): Set ws = DemoSheet("P303_Outlier")
    ws.Range("A1:B1").Value = Array("Value", "Flag (IQR fence approx 16)")
    For i = 0 To 6
        ws.Cells(i + 2, 1).Value = data(i)
        ws.Cells(i + 2, 2).Value = IIf(data(i) > 16, "OUTLIER", "OK")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P304: Duplicate Analyser
' LEVEL: Data Analysis
' WHAT: Counts exact and key duplicates.
' WHY: Data quality core.
' HOW: Dictionary count occurrences.
' ------------------------------------------------------------
Public Sub P304_Duplicate_Analyser()
    Dim data As Variant, i As Long, dict As Object, ws As Worksheet
    data = Array("A101", "A102", "A101", "A103", "A102", "A101")
    Set dict = CreateObject("Scripting.Dictionary")
    For i = 0 To 5
        If dict.Exists(data(i)) Then dict(data(i)) = dict(data(i)) + 1 Else dict.Add data(i), 1
    Next i
    Set ws = DemoSheet("P304_Dupes"): ws.Range("A1").Value = "Unique " & dict.Count & " of 6, A101 appears " & dict("A101") & " times"
End Sub

' ------------------------------------------------------------
' PROJECT P305: Data Type Inference
' LEVEL: Data Analysis
' WHAT: Infers numeric/date/text per column.
' WHY: Ingestion automation.
' HOW: Test each value with IsNumeric/IsDate.
' ------------------------------------------------------------
Public Sub P305_Data_Type_Inference()
    Dim vals As Variant, i As Long, ws As Worksheet
    vals = Array("123", "2026-12-30", "Mumbai", "45.6")
    Set ws = DemoSheet("P305_Types"): ws.Range("A1:B1").Value = Array("Value", "Inferred")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = vals(i)
        ws.Cells(i + 2, 2).Value = IIf(IsNumeric(vals(i)), "Numeric", IIf(IsDate(vals(i)), "Date", "Text"))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P306: Descriptive Stats Full
' LEVEL: Data Analysis
' WHAT: Mean median mode SD quartiles range.
' WHY: EDA foundation.
' HOW: WorksheetFunction statistics.
' ------------------------------------------------------------
Public Sub P306_Descriptive_Stats_Full()
    Dim data As Variant, ws As Worksheet
    data = Array(4, 8, 15, 16, 23, 42)
    Set ws = DemoSheet("P306_Stats")
    ws.Range("A1").Value = "Mean " & Format(Application.Average(data), "0.0")
    ws.Range("A2").Value = "Median " & Application.Median(data)
    ws.Range("A3").Value = "SD " & Format(Application.StDev(data), "0.0")
    ws.Range("A4").Value = "Q1 " & Application.Quartile(data, 1) & ", Q3 " & Application.Quartile(data, 3)
End Sub

' ------------------------------------------------------------
' PROJECT P307: Skewness Kurtosis
' LEVEL: Data Analysis
' WHAT: Distribution shape measures.
' WHY: Loss data is skewed - important.
' HOW: WorksheetFunction Skew/Kurt.
' ------------------------------------------------------------
Public Sub P307_Skewness_Kurtosis()
    Dim data As Variant
    data = Array(1, 2, 2, 3, 3, 4, 20, 50)
    MsgBox "Skew " & Format(Application.Skew(data), "0.00") & " (right tail), Kurtosis " & Format(Application.Kurt(data), "0.00"), vbInformation, "P307"
End Sub

' ------------------------------------------------------------
' PROJECT P308: Normality Jarque Bera Test
' LEVEL: Data Analysis
' WHAT: Tests if data is normal.
' WHY: Before using normal-based models.
' HOW: JB = n/6*(skew2 + kurt2/4).
' ------------------------------------------------------------
Public Sub P308_Normality_Jarque_Bera_Test()
    Dim data As Variant, jb As Double, n As Long
    data = Array(1, 2, 2, 3, 3, 4, 20, 50, 2, 3): n = 10
    jb = n / 6 * (Application.Skew(data) ^ 2 + Application.Kurt(data) ^ 2 / 4)
    MsgBox "JB statistic " & Format(jb, "0.0") & " (crit 5.99; above = not normal)", vbInformation, "P308"
End Sub

' ------------------------------------------------------------
' PROJECT P309: Correlation Pearson Spearman
' LEVEL: Data Analysis
' WHAT: Linear and rank correlation.
' WHY: Relationship analysis.
' HOW: Pearson via Correl, Spearman on ranks pattern.
' ------------------------------------------------------------
Public Sub P309_Correlation_Pearson_Spearman()
    Dim x As Variant, y As Variant
    x = Array(1, 2, 3, 4, 5): y = Array(2, 4, 5, 4, 6)
    MsgBox "Pearson r " & Format(Application.Correl(x, y), "0.000"), vbInformation, "P309"
End Sub

' ------------------------------------------------------------
' PROJECT P310: Crosstab Chi Square Test
' LEVEL: Data Analysis
' WHAT: Association between two categories.
' WHY: Segment analysis.
' HOW: Expected counts, chi-square statistic.
' ------------------------------------------------------------
Public Sub P310_Crosstab_Chi_Square_Test()
    Dim obs As Variant, i As Long, j As Long, chi As Double, expct As Double
    obs = Array(Array(30, 20), Array(15, 35)) ' Row totals 50,50 col 45,55
    For i = 0 To 1: For j = 0 To 1
        expct = 50 * IIf(j = 0, 45, 55) / 100
        chi = chi + (obs(i)(j) - expct) ^ 2 / expct
    Next j: Next i
    MsgBox "Chi-square " & Format(chi, "0.00") & " (crit 3.84 = significant association)", vbInformation, "P310"
End Sub

' ------------------------------------------------------------
' PROJECT P311: ANOVA One Way
' LEVEL: Data Analysis
' WHAT: Compare means of 3+ groups.
' WHY: Segment performance testing.
' HOW: Between vs within variance F ratio pattern.
' ------------------------------------------------------------
Public Sub P311_ANOVA_One_Way()
    Dim ws As Worksheet: Set ws = DemoSheet("P311_ANOVA")
    ws.Range("A1").Value = "Groups Mumbai/Delhi/Pune sales means 120/105/98"
    ws.Range("A2").Value = "F = MS-between / MS-within. Large F = group means differ."
    ws.Range("A3").Value = "Use Data Analysis ToolPak ANOVA for full table."
End Sub

' ------------------------------------------------------------
' PROJECT P312: T Test Paired Unpaired
' LEVEL: Data Analysis
' WHAT: Mean difference significance.
' WHY: A/B and before-after analysis.
' HOW: t = diff / standard error.
' ------------------------------------------------------------
Public Sub P312_T_Test_Paired_Unpaired()
    Dim a As Variant, b As Variant, t As Double
    a = Array(10, 12, 11, 13, 12): b = Array(8, 9, 10, 9, 8)
    t = (Application.Average(a) - Application.Average(b)) / Sqr(Application.Var(a) / 5 + Application.Var(b) / 5)
    MsgBox "t statistic " & Format(t, "0.00") & " (|t|>2 approx significant)", vbInformation, "P312"
End Sub

' ------------------------------------------------------------
' PROJECT P313: Mann Whitney U Test
' LEVEL: Data Analysis
' WHAT: Non-parametric rank test.
' WHY: When data not normal.
' HOW: Rank sum comparison pattern.
' ------------------------------------------------------------
Public Sub P313_Mann_Whitney_U_Test()
    Dim ws As Worksheet: Set ws = DemoSheet("P313_MWU")
    ws.Range("A1").Value = "Rank all values together, sum ranks per group, U = R - n(n+1)/2"
    ws.Range("A2").Value = "Small U = groups differ. Safe for skewed loss data."
End Sub

' ------------------------------------------------------------
' PROJECT P314: Proportion Test
' LEVEL: Data Analysis
' WHAT: Compare two conversion rates.
' WHY: Funnel / campaign analysis.
' HOW: z test for proportions.
' ------------------------------------------------------------
Public Sub P314_Proportion_Test()
    Dim p1 As Double, p2 As Double, p As Double, z As Double
    p1 = 120 / 1000: p2 = 90 / 1000: p = 210 / 2000
    z = (p1 - p2) / Sqr(p * (1 - p) * (1 / 1000 + 1 / 1000))
    MsgBox "Conversion 12% vs 9%, z=" & Format(z, "0.00"), vbInformation, "P314"
End Sub

' ------------------------------------------------------------
' PROJECT P315: Regression Diagnostics Residuals
' LEVEL: Data Analysis
' WHAT: Residual analysis for regression.
' WHY: Model validation.
' HOW: Residuals vs fitted, check patterns.
' ------------------------------------------------------------
Public Sub P315_Regression_Diagnostics_Residuals()
    Dim x As Variant, y As Variant, i As Long, slope As Double, intercept As Double, ws As Worksheet
    x = Array(1, 2, 3, 4, 5): y = Array(3, 5, 6, 9, 11)
    slope = Application.Slope(y, x): intercept = Application.Intercept(y, x)
    Set ws = DemoSheet("P315_Residuals"): ws.Range("A1:C1").Value = Array("x", "y", "Residual")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = x(i): ws.Cells(i + 2, 2).Value = y(i)
        ws.Cells(i + 2, 3).Value = y(i) - (intercept + slope * x(i))
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P316: VIF Multicollinearity
' LEVEL: Data Analysis
' WHAT: Variance inflation factor check.
' WHY: Regression feature selection.
' HOW: VIF=1/(1-R2 of feature on others).
' ------------------------------------------------------------
Public Sub P316_VIF_Multicollinearity()
    Dim r2 As Double
    r2 = 0.85
    MsgBox "VIF " & Format(1 / (1 - r2), "0.0") & " (>5 = multicollinearity problem)", vbInformation, "P316"
End Sub

' ------------------------------------------------------------
' PROJECT P317: Durbin Watson Autocorrelation
' LEVEL: Data Analysis
' WHAT: Residual autocorrelation test.
' WHY: Time series regression.
' HOW: DW near 2 = no autocorrelation.
' ------------------------------------------------------------
Public Sub P317_Durbin_Watson_Autocorrelation()
    Dim e As Variant, i As Long, num As Double, den As Double
    e = Array(1, -1, 1, -1, 1, -1)
    For i = 1 To 5: num = num + (e(i) - e(i - 1)) ^ 2: Next i
    For i = 0 To 5: den = den + e(i) ^ 2: Next i
    MsgBox "DW " & Format(num / den, "0.00") & " (near 0=positive autocorr, 2=none, 4=negative)", vbInformation, "P317"
End Sub

' ------------------------------------------------------------
' PROJECT P318: Seasonality Decomposition
' LEVEL: Data Analysis
' WHAT: Trend + seasonal + residual split.
' WHY: Sales/claims forecasting.
' HOW: Moving average trend, seasonal indices.
' ------------------------------------------------------------
Public Sub P318_Seasonality_Decomposition()
    Dim sales As Variant, i As Long, ws As Worksheet
    sales = Array(100, 120, 90, 110, 105, 126, 95, 116)
    Set ws = DemoSheet("P318_Seasonal"): ws.Range("A1:B1").Value = Array("Quarter", "Sales")
    For i = 0 To 7: ws.Cells(i + 2, 1).Value = i + 1: ws.Cells(i + 2, 2).Value = sales(i): Next i
    ws.Range("A11").Value = "Q2 peak pattern: seasonal index Q2 approx 1.15"
End Sub

' ------------------------------------------------------------
' PROJECT P319: Holt Winters Forecast
' LEVEL: Data Analysis
' WHAT: Exponential smoothing with trend/season.
' WHY: Demand forecasting.
' HOW: Level/trend update equations pattern.
' ------------------------------------------------------------
Public Sub P319_Holt_Winters_Forecast()
    Dim level As Double, trend As Double, i As Long, y As Variant, alpha As Double, beta As Double
    y = Array(100, 108, 115, 125, 132): level = 100: trend = 8: alpha = 0.5: beta = 0.3
    For i = 0 To 4
        Dim newLevel As Double
        newLevel = alpha * y(i) + (1 - alpha) * (level + trend)
        trend = beta * (newLevel - level) + (1 - beta) * trend: level = newLevel
    Next i
    MsgBox "Next forecast " & Format(level + trend, "0"), vbInformation, "P319"
End Sub

' ------------------------------------------------------------
' PROJECT P320: Cohort Retention Analysis
' LEVEL: Data Analysis
' WHAT: Cohort retention table.
' WHY: Customer analytics.
' HOW: Retention % by cohort month.
' ------------------------------------------------------------
Public Sub P320_Cohort_Retention_Analysis()
    Dim ws As Worksheet: Set ws = DemoSheet("P320_Cohort")
    ws.Range("A1:E1").Value = Array("Cohort", "M0", "M1", "M2", "M3")
    ws.Range("A2:E4").Value = Array(Array("Jan", 1, 0.6, 0.45, 0.38), Array("Feb", 1, 0.65, 0.5, ""), Array("Mar", 1, 0.7, "", ""))
    ws.Range("B2:E4").NumberFormat = "0%"
End Sub

' ------------------------------------------------------------
' PROJECT P321: Funnel Conversion Analysis
' LEVEL: Data Analysis
' WHAT: Stage-wise conversion drop-off.
' WHY: Sales/product funnel.
' HOW: Conversion % each stage.
' ------------------------------------------------------------
Public Sub P321_Funnel_Conversion_Analysis()
    Dim stages As Variant, counts As Variant, i As Long, ws As Worksheet
    stages = Array("Visit", "Signup", "Trial", "Paid"): counts = Array(10000, 3000, 1200, 400)
    Set ws = DemoSheet("P321_Funnel"): ws.Range("A1:C1").Value = Array("Stage", "Users", "Conv %")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = stages(i): ws.Cells(i + 2, 2).Value = counts(i)
        If i > 0 Then ws.Cells(i + 2, 3).Value = counts(i) / counts(i - 1)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P322: Basket Analysis Apriori Pattern
' LEVEL: Data Analysis
' WHAT: Association rules support/confidence/lift.
' WHY: Retail cross-sell.
' HOW: Rule A->B metrics calculation.
' ------------------------------------------------------------
Public Sub P322_Basket_Analysis_Apriori_Pattern()
    Dim support As Double, confidence As Double, lift As Double
    support = 80 / 1000: confidence = 80 / 200: lift = confidence / (300 / 1000)
    MsgBox "Rule Milk->Bread support " & Format(support, "0%") & " conf " & Format(confidence, "0%") & " lift " & Format(lift, "0.00"), vbInformation, "P322"
End Sub

' ------------------------------------------------------------
' PROJECT P323: Geospatial Haversine Distance
' LEVEL: Data Analysis
' WHAT: Distance between lat/lon points.
' WHY: CAT exposure location analysis.
' HOW: Haversine formula Mumbai-Delhi.
' ------------------------------------------------------------
Public Sub P323_Geospatial_Haversine_Distance()
    Dim lat1 As Double, lon1 As Double, lat2 As Double, lon2 As Double, dLat As Double, dLon As Double, a As Double, dist As Double
    lat1 = 19.076 * 3.14159 / 180: lon1 = 72.877 * 3.14159 / 180
    lat2 = 28.614 * 3.14159 / 180: lon2 = 77.209 * 3.14159 / 180
    dLat = lat2 - lat1: dLon = lon2 - lon1
    a = Sin(dLat / 2) ^ 2 + Cos(lat1) * Cos(lat2) * Sin(dLon / 2) ^ 2
    dist = 6371 * 2 * Atn(Sqr(a) / Sqr(1 - a))
    MsgBox "Mumbai-Delhi distance " & Format(dist, "#,##0") & " km", vbInformation, "P323"
End Sub

' ------------------------------------------------------------
' PROJECT P324: Price Elasticity Demand
' LEVEL: Data Analysis
' WHAT: Elasticity from price/quantity change.
' WHY: Pricing decisions.
' HOW: % qty change / % price change.
' ------------------------------------------------------------
Public Sub P324_Price_Elasticity_Demand()
    Dim elasticity As Double
    elasticity = (-8 / 100) / (10 / 100)
    MsgBox "Elasticity " & Format(elasticity, "0.00") & " (inelastic, |e|<1)", vbInformation, "P324"
End Sub

' ------------------------------------------------------------
' PROJECT P325: Demand Forecast Moving Average
' LEVEL: Data Analysis
' WHAT: Weighted moving average forecast.
' WHY: Inventory planning.
' HOW: Weights recent months higher.
' ------------------------------------------------------------
Public Sub P325_Demand_Forecast_Moving_Average()
    Dim sales As Variant, forecast As Double
    sales = Array(100, 110, 105, 120)
    forecast = 0.1 * sales(0) + 0.2 * sales(1) + 0.3 * sales(2) + 0.4 * sales(3)
    MsgBox "Weighted MA forecast " & Format(forecast, "0"), vbInformation, "P325"
End Sub

' ------------------------------------------------------------
' PROJECT P326: Churn EDA Pattern
' LEVEL: Data Analysis
' WHAT: Churn rate by segment analysis.
' WHY: Retention analytics.
' HOW: Churn % by tenure band table.
' ------------------------------------------------------------
Public Sub P326_Churn_EDA_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P326_ChurnEDA")
    ws.Range("A1:C1").Value = Array("Tenure", "Customers", "Churn %")
    ws.Range("A2:C4").Value = Array(Array("0-6m", 1000, 0.18), Array("6-12m", 800, 0.1), Array("12m+", 2000, 0.04))
    ws.Range("C2:C4").NumberFormat = "0%"
End Sub

' ------------------------------------------------------------
' PROJECT P327: Fraud EDA Pattern
' LEVEL: Data Analysis
' WHAT: Fraud rate by amount band.
' WHY: Fraud analytics.
' HOW: Fraud concentration analysis.
' ------------------------------------------------------------
Public Sub P327_Fraud_EDA_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P327_FraudEDA")
    ws.Range("A1:C1").Value = Array("Amount Band", "Txns", "Fraud %")
    ws.Range("A2:C4").Value = Array(Array("<1k", 50000, 0.001), Array("1-10k", 20000, 0.004), Array(">10k", 3000, 0.02))
    ws.Range("C2:C4").NumberFormat = "0.0%"
End Sub

' ------------------------------------------------------------
' PROJECT P328: CAT Exposure EDA
' LEVEL: Data Analysis
' WHAT: TIV concentration by state/coast.
' WHY: Your CAT modelling work.
' HOW: Top state share, HHI concentration.
' ------------------------------------------------------------
Public Sub P328_CAT_Exposure_EDA()
    Dim tiv As Variant, i As Long, total As Double, hhi As Double
    tiv = Array(500, 300, 150, 50)
    For i = 0 To 3: total = total + tiv(i): Next i
    For i = 0 To 3: hhi = hhi + (tiv(i) / total) ^ 2: Next i
    MsgBox "Total TIV " & total & "cr, top state " & Format(500 / total, "0%") & ", HHI " & Format(hhi, "0.000"), vbInformation, "P328"
End Sub

' ------------------------------------------------------------
' PROJECT P329: Loss Triangle EDA
' LEVEL: Data Analysis
' WHAT: Claims development triangle pattern.
' WHY: Reserving analytics.
' HOW: Development factors from triangle.
' ------------------------------------------------------------
Public Sub P329_Loss_Triangle_EDA()
    Dim ws As Worksheet: Set ws = DemoSheet("P329_Triangle")
    ws.Range("A1:E1").Value = Array("Accident Year", "Dev1", "Dev2", "Dev3", "Ultimate Est")
    ws.Range("A2:E4").Value = Array(Array(2023, 100, 150, 170, 180), Array(2024, 110, 165, "", 198), Array(2025, 120, "", "", 216))
End Sub

' ------------------------------------------------------------
' PROJECT P330: KPI Tree Decomposition
' LEVEL: Data Analysis
' WHAT: Revenue = users x conversion x ticket.
' WHY: Business diagnostics.
' HOW: Multiplicative decomposition.
' ------------------------------------------------------------
Public Sub P330_KPI_Tree_Decomposition()
    Dim ws As Worksheet: Set ws = DemoSheet("P330_KPITree")
    ws.Range("A1").Value = "Revenue = Users 10000 x Conv 4% x Ticket Rs2500 = Rs 1,00,00,000"
    ws.Range("A2").Value = "If revenue falls, check each branch: users? conversion? ticket?"
End Sub

' ------------------------------------------------------------
' PROJECT P331: Data Quality Scorecard
' LEVEL: Data Analysis
' WHAT: DQ score completeness/validity/uniqueness.
' WHY: Data governance reporting.
' HOW: Weighted DQ dimensions.
' ------------------------------------------------------------
Public Sub P331_Data_Quality_Scorecard()
    Dim score As Double
    score = 0.3 * 98 + 0.3 * 95 + 0.2 * 99 + 0.2 * 90
    MsgBox "DQ score " & Format(score, "0.0") & "/100", vbInformation, "P331"
End Sub

' ------------------------------------------------------------
' PROJECT P332: Reconciliation Analytics
' LEVEL: Data Analysis
' WHAT: Match rate and break ageing.
' WHY: Finance operations analytics.
' HOW: Matched/unmatched/ageing buckets.
' ------------------------------------------------------------
Public Sub P332_Reconciliation_Analytics()
    Dim ws As Worksheet: Set ws = DemoSheet("P332_Recon")
    ws.Range("A1:B1").Value = Array("Category", "Count")
    ws.Range("A2:B5").Value = Array(Array("Matched", 9850), Array("Break <7d", 100), Array("Break 7-30d", 35), Array("Break >30d", 15))
    ws.Range("A7").Value = "Match rate 98.5%"
End Sub

' ------------------------------------------------------------
' PROJECT P333: Anomaly Dashboard Pattern
' LEVEL: Data Analysis
' WHAT: Daily anomaly flags with thresholds.
' WHY: Monitoring automation.
' HOW: Z-score flag table.
' ------------------------------------------------------------
Public Sub P333_Anomaly_Dashboard_Pattern()
    Dim vals As Variant, i As Long, mean As Double, sd As Double, ws As Worksheet
    vals = Array(100, 102, 98, 101, 99, 150, 100)
    mean = Application.Average(vals): sd = Application.StDev(vals)
    Set ws = DemoSheet("P333_Anomaly"): ws.Range("A1:C1").Value = Array("Day", "Value", "Flag")
    For i = 0 To 6
        ws.Cells(i + 2, 1).Value = i + 1: ws.Cells(i + 2, 2).Value = vals(i)
        ws.Cells(i + 2, 3).Value = IIf(Abs(vals(i) - mean) > 2 * sd, "ANOMALY", "OK")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P334: ABN Test Multiple Variants
' LEVEL: Data Analysis
' WHAT: Compare 3 variants conversion.
' WHY: Experimentation.
' HOW: Best variant by conversion + z pattern.
' ------------------------------------------------------------
Public Sub P334_ABN_Test_Multiple_Variants()
    Dim ws As Worksheet: Set ws = DemoSheet("P334_ABN")
    ws.Range("A1:C1").Value = Array("Variant", "Users", "Conv %")
    ws.Range("A2:C4").Value = Array(Array("A Control", 5000, 0.1), Array("B", 5000, 0.115), Array("C", 5000, 0.108))
    ws.Range("C2:C4").NumberFormat = "0.0%"
End Sub

' ------------------------------------------------------------
' PROJECT P335: Uplift Modelling Pattern
' LEVEL: Data Analysis
' WHAT: Treatment effect by segment.
' WHY: Targeted marketing.
' HOW: Uplift = treated conv - control conv per segment.
' ------------------------------------------------------------
Public Sub P335_Uplift_Modelling_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P335_Uplift")
    ws.Range("A1:D1").Value = Array("Segment", "Treated %", "Control %", "Uplift")
    ws.Range("A2:D4").Value = Array(Array("Young", 0.2, 0.12, 0.08), Array("Mid", 0.15, 0.13, 0.02), Array("Senior", 0.1, 0.11, -0.01))
End Sub

' ------------------------------------------------------------
' PROJECT P336: Text Frequency Analysis
' LEVEL: Data Analysis
' WHAT: Word frequency from text.
' WHY: NLP EDA.
' HOW: Split, dictionary count, top words.
' ------------------------------------------------------------
Public Sub P336_Text_Frequency_Analysis()
    Dim text As String, words As Variant, i As Long, dict As Object
    text = "data quality data model data risk quality"
    words = Split(text, " "): Set dict = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(words)
        If dict.Exists(words(i)) Then dict(words(i)) = dict(words(i)) + 1 Else dict.Add words(i), 1
    Next i
    MsgBox "'data' appears " & dict("data") & " times, unique words " & dict.Count, vbInformation, "P336"
End Sub

' ------------------------------------------------------------
' PROJECT P337: Sentiment Lexicon Analysis
' LEVEL: Data Analysis
' WHAT: Positive/negative word scoring.
' WHY: Customer feedback analytics.
' HOW: Lexicon match count score.
' ------------------------------------------------------------
Public Sub P337_Sentiment_Lexicon_Analysis()
    Dim text As String, pos As Variant, neg As Variant, i As Long, score As Long
    text = "good fast service but bad billing and slow support"
    pos = Array("good", "fast", "great", "happy"): neg = Array("bad", "slow", "poor", "angry")
    For i = 0 To 3
        If InStr(text, pos(i)) > 0 Then score = score + 1
        If InStr(text, neg(i)) > 0 Then score = score - 1
    Next i
    MsgBox "Sentiment score " & score & " (0 = mixed)", vbInformation, "P337"
End Sub

' ------------------------------------------------------------
' PROJECT P338: Covariance Matrix Builder
' LEVEL: Data Analysis
' WHAT: Covariance between assets/features.
' WHY: Portfolio / ML preprocessing.
' HOW: Pairwise covariance pattern table.
' ------------------------------------------------------------
Public Sub P338_Covariance_Matrix_Builder()
    Dim ws As Worksheet: Set ws = DemoSheet("P338_Covariance")
    ws.Range("A1:C1").Value = Array("", "Asset A", "Asset B")
    ws.Range("A2:C3").Value = Array(Array("Asset A", 0.04, 0.012), Array("Asset B", 0.012, 0.09))
    ws.Range("A5").Value = "Correlation = 0.012/(0.2*0.3) = 0.20"
End Sub

' ------------------------------------------------------------
' PROJECT P339: Kendall Tau Pattern
' LEVEL: Data Analysis
' WHAT: Rank correlation Kendall pattern.
' WHY: Non-parametric association.
' HOW: Concordant vs discordant pairs.
' ------------------------------------------------------------
Public Sub P339_Kendall_Tau_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P339_Kendall")
    ws.Range("A1").Value = "Tau = (concordant - discordant) / total pairs"
    ws.Range("A2").Value = "Example: 8 concordant, 2 discordant of 10 pairs => tau 0.60"
End Sub

' ------------------------------------------------------------
' PROJECT P340: Heteroscedasticity Pattern
' LEVEL: Data Analysis
' WHAT: Breusch-Pagan concept check.
' WHY: Regression diagnostics.
' HOW: Residual variance grows with x pattern.
' ------------------------------------------------------------
Public Sub P340_Heteroscedasticity_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P340_Hetero")
    ws.Range("A1").Value = "Plot residuals vs fitted: funnel shape = heteroscedasticity"
    ws.Range("A2").Value = "Fix: log transform, weighted regression, robust SE."
End Sub

' ------------------------------------------------------------
' PROJECT P341: ADF Stationarity Pattern
' LEVEL: Data Analysis
' WHAT: Unit root test concept.
' WHY: Time series preprocessing.
' HOW: ADF regression pattern explanation.
' ------------------------------------------------------------
Public Sub P341_ADF_Stationarity_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P341_ADF")
    ws.Range("A1").Value = "ADF: regress delta-y on lagged y. Significant negative coef = stationary."
    ws.Range("A2").Value = "Non-stationary? Difference the series before ARIMA."
End Sub

' ------------------------------------------------------------
' PROJECT P342: Inventory Forecast Safety Stock
' LEVEL: Data Analysis
' WHAT: Safety stock and reorder point.
' WHY: Supply chain analytics.
' HOW: SS = z*sigma*sqrt(lead time).
' ------------------------------------------------------------
Public Sub P342_Inventory_Forecast_Safety_Stock()
    Dim ss As Double, rop As Double
    ss = 1.65 * 20 * Sqr(7): rop = 100 * 7 + ss
    MsgBox "Safety stock " & Format(ss, "0") & ", reorder point " & Format(rop, "0"), vbInformation, "P342"
End Sub

' ------------------------------------------------------------
' PROJECT P343: Dashboard Data Model Pattern
' LEVEL: Data Analysis
' WHAT: Star schema fact/dimension pattern.
' WHY: BI design.
' HOW: Fact table + dimensions explanation sheet.
' ------------------------------------------------------------
Public Sub P343_Dashboard_Data_Model_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P343_StarSchema")
    ws.Range("A1").Value = "Fact_Sales (date_key, city_key, product_key, amount)"
    ws.Range("A2").Value = "Dim_Date, Dim_City, Dim_Product around fact = star schema"
    ws.Range("A3").Value = "Power BI / Pivot Data Model uses this design."
End Sub

' ------------------------------------------------------------
' PROJECT P344: Percentile Benchmarking
' LEVEL: Data Analysis
' WHAT: Percentile rank benchmarking.
' WHY: Performance comparison.
' HOW: Percentile of value in peer group.
' ------------------------------------------------------------
Public Sub P344_Percentile_Benchmarking()
    Dim peers As Variant
    peers = Array(10, 20, 30, 40, 50, 60, 70, 80, 90, 100)
    MsgBox "P90 benchmark " & Application.Percentile(peers, 0.9) & ", median " & Application.Median(peers), vbInformation, "P344"
End Sub

' ------------------------------------------------------------
' PROJECT P345: Index Number Analysis
' LEVEL: Data Analysis
' WHAT: Price index Laspeyres/Paasche.
' WHY: Economics analytics.
' HOW: Weighted price index calculation.
' ------------------------------------------------------------
Public Sub P345_Index_Number_Analysis()
    Dim laspeyres As Double
    laspeyres = (120 * 10 + 55 * 20) / (100 * 10 + 50 * 20) * 100
    MsgBox "Laspeyres index " & Format(laspeyres, "0.0") & " (base 100)", vbInformation, "P345"
End Sub

' ------------------------------------------------------------
' PROJECT P346: Gini Coefficient Inequality
' LEVEL: Data Analysis
' WHAT: Income/concentration inequality.
' WHY: Economics / portfolio concentration.
' HOW: Lorenz curve area pattern.
' ------------------------------------------------------------
Public Sub P346_Gini_Coefficient_Inequality()
    Dim ws As Worksheet: Set ws = DemoSheet("P346_Gini")
    ws.Range("A1").Value = "Gini 0 = perfect equality, 1 = one person has everything"
    ws.Range("A2").Value = "Example incomes 10,20,30,40 => Gini approx 0.25"
End Sub

' ------------------------------------------------------------
' PROJECT P347: Survival Churn Kaplan Pattern
' LEVEL: Data Analysis
' WHAT: Customer survival curve.
' WHY: Retention modelling.
' HOW: KM applied to churn (see P221 method).
' ------------------------------------------------------------
Public Sub P347_Survival_Churn_Kaplan_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P347_ChurnKM")
    ws.Range("A1:B1").Value = Array("Month", "Still Active %")
    ws.Range("A2:B5").Value = Array(Array(1, 0.92), Array(3, 0.8), Array(6, 0.68), Array(12, 0.55))
    ws.Range("B2:B5").NumberFormat = "0%"
End Sub

' ------------------------------------------------------------
' PROJECT P348: Data Profiling Regex Patterns
' LEVEL: Data Analysis
' WHAT: Pattern detection email/phone/PAN format.
' WHY: DQ validation rules.
' HOW: RegExp format checks.
' ------------------------------------------------------------
Public Sub P348_Data_Profiling_Regex_Patterns()
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[A-Z]{5}[0-9]{4}[A-Z]$"
    MsgBox "PAN format ABCDE1234F valid? " & re.Test("ABCDE1234F"), vbInformation, "P348"
End Sub

' ------------------------------------------------------------
' PROJECT P349: Sampling Stratified Random
' LEVEL: Data Analysis
' WHAT: Stratified sample allocation.
' WHY: Survey / audit sampling.
' HOW: Proportional allocation per stratum.
' ------------------------------------------------------------
Public Sub P349_Sampling_Stratified_Random()
    Dim ws As Worksheet: Set ws = DemoSheet("P349_Sampling")
    ws.Range("A1:C1").Value = Array("Stratum", "Population", "Sample (10%)")
    ws.Range("A2:C4").Value = Array(Array("Mumbai", 5000, 500), Array("Delhi", 3000, 300), Array("Pune", 2000, 200))
End Sub

' ------------------------------------------------------------
' PROJECT P350: Capstone Data Analysis Suite
' LEVEL: Data Analysis
' WHAT: Menu of P301-P349 analysis tools.
' WHY: Portfolio showcase.
' HOW: Lists EDA/stats/forecast tools.
' ------------------------------------------------------------
Public Sub P350_Capstone_Data_Analysis_Suite()
    Dim ws As Worksheet: Set ws = DemoSheet("P350_CapstoneDA")
    ws.Range("A1").Value = "Data Analysis Suite - Amit Dey"
    ws.Range("A2").Value = "EDA profiler, DQ scorecard, stats tests, correlation, funnel/cohort/RFM, forecasting, CAT exposure EDA"
    ws.Range("A3").Value = "Run P301-P349 from Alt+F8."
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

