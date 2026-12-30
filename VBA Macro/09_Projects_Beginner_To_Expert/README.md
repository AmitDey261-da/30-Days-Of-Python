# VBA Projects — Beginner to Expert (400 Projects)

For **Amit Dey**. Simplest to most complex. Every project code has detailed comments:
**WHAT it does, WHY useful, HOW it works step-by-step**, plus inline comments explaining key lines.

## How to use
1. Open Excel, save as `.xlsm`, press **Alt+F11**.
2. **File > Import File** each `.bas` file in this folder.
3. Press **Alt+F8**, choose a `P###` macro, Run. Read its comments before running.
4. Change values, break it, fix it. That is how expert level comes.

## Safety
Projects create their own demo sheets. No real files are deleted, no real email is sent.
SQL / web / Outlook projects are **patterns** with placeholders — replace with your own server/site only where you have permission.

## Honest count
This collection contains **400 complete projects**, numbered P001-P400 in four batches:
Batch 1 P001-P100 (Beginner-Expert), Batch 2 P101-P200, Batch 3 P201-P300 (Advanced/Expert quant, risk, AI), Batch 4 P301-P400 (Data Analysis + AI/ML).
400 quality explained projects will teach more than thousands of copy-paste snippets.

## Files
- `01_Beginner_Projects.bas` — P001-P025
- `02_Intermediate_Projects.bas` — P026-P050
- `03_Advanced_Projects.bas` — P051-P075
- `04_Expert_Projects.bas` — P076-P100
- `05_Beginner_Projects_2.bas` — P101-P125
- `06_Intermediate_Projects_2.bas` — P126-P150
- `07_Advanced_Projects_2.bas` — P151-P175
- `08_Expert_Projects_2.bas` — P176-P200
- `09_Advanced_Projects_3.bas` — P201-P250
- `10_Expert_Projects_3.bas` — P251-P300
- `11_DataAnalysis_Projects.bas` — P301-P350
- `12_AI_ML_Projects.bas` — P351-P400
- `sample_data.csv` — sample data for import projects

## Beginner (P001-P025) — `01_Beginner_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P001 | Hello Message Box | Shows a welcome message box. |
| P002 | Simple Calculator | Adds, subtracts, multiplies, divides two numbers from InputBox. |
| P003 | Grade Checker | Gives grade A/B/C/F from marks. |
| P004 | EMI Calculator | Calculates monthly loan EMI. |
| P005 | Temperature Converter | Celsius to Fahrenheit and back. |
| P006 | Format Header Row | Makes header bold, coloured, centred. |
| P007 | Auto Serial Number | Adds 1,2,3... in column A. |
| P008 | Highlight Duplicates | Colours duplicate names yellow. |
| P009 | Remove Blank Rows | Deletes rows where column A is empty. |
| P010 | Copy Sheet | Copies active sheet with date name. |
| P011 | Protect Sheet | Protects sheet, unlocks input cells. |
| P012 | Print Settings | Sets landscape, fit to page, titles. |
| P013 | Date Difference | Days between two dates. |
| P014 | Age Calculator | Exact age in years from birth date. |
| P015 | Currency Format | Formats numbers as Indian Rupees. |
| P016 | Find And Replace | Replaces Mumbai with Bombay in sheet. |
| P017 | Sort Data | Sorts by Sales descending. |
| P018 | Filter Data | AutoFilter city = Mumbai. |
| P019 | Sum By Colour | Sums cells with yellow fill. |
| P020 | Count Words | Counts words in a sentence. |
| P021 | Password Generator | Random 10-character password. |
| P022 | Random Sample Names | Picks random winner from list. |
| P023 | Invoice Total | Qty x Price + GST invoice. |
| P024 | Attendance Counter | Counts Present/Absent with COUNTIF. |
| P025 | Birthday Reminder Pattern | Lists birthdays in next 7 days. |

## Intermediate (P026-P050) — `02_Intermediate_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P026 | Reconcile Two Sheets | Compares IDs in Sheet A vs B, lists missing. |
| P027 | Data Quality Checker | Counts missing, duplicates, negative values. |
| P028 | Summary By Category | Total sales per city using Dictionary. |
| P029 | Pivot Table Creator | Creates PivotTable city vs sales. |
| P030 | Chart Creator | Column chart sales by name. |
| P031 | Dashboard KPI | KPI boxes total, average, max with formatting. |
| P032 | CSV Import Export | Writes CSV file and reads it back. |
| P033 | Split Workbook By Value | One sheet per city from data. |
| P034 | Merge Sheets | Combines demo sheets into one. |
| P035 | Outlook Email Pattern | Creates draft email, does NOT send. |
| P036 | PDF Export | Exports sheet to PDF. |
| P037 | Folder File Lister | Lists files in workbook folder. |
| P038 | Rename Files Pattern | Shows rename plan, does not rename. |
| P039 | Data Validation Builder | Dropdown list in cells. |
| P040 | Conditional Formatting Rules | Red fill sales below 90000, green above 120000. |
| P041 | Lookup Helper XLOOKUP Style | Find sales by name with INDEX/MATCH logic. |
| P042 | VLOOKUP Replacement Dictionary | Fast lookup for 100k rows using Dictionary. |
| P043 | Text Cleaner | Trim, proper case, remove extra spaces. |
| P044 | Advanced Duplicate Remover | RemoveDuplicates on Name+City. |
| P045 | Transpose Data | Rows become columns. |
| P046 | Unpivot Data | Wide months to long rows. |
| P047 | Calendar Generator | Month calendar grid. |
| P048 | Loan Amortisation Schedule | Month-wise principal/interest/balance. |
| P049 | SIP Calculator | Future value of monthly SIP. |
| P050 | Exposure Summary And Loss Ratio | TIV by state + loss ratio. |

## Advanced (P051-P075) — `03_Advanced_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P051 | UserForm CRUD Pattern | Add/Edit/Delete records pattern with validation. |
| P052 | Login Form Pattern | Username/password check pattern, hashed comparison note. |
| P053 | Dynamic Dependent Dropdowns | City list changes by selected State. |
| P054 | Web Scraping Table Pattern | GET page, parse table rows pattern. |
| P055 | JSON Parser Mini | Extract value by key from simple JSON. |
| P056 | RegExp Email Phone Extractor | Extract emails from text. |
| P057 | SQL Server CRUD Pattern | ADODB parameter query pattern. |
| P058 | Bulk Import To SQL Pattern | Loop sheet rows, insert with transaction pattern. |
| P059 | API GET Pattern | Call REST API, show status and JSON. |
| P060 | Class Module Portfolio | Portfolio class pattern: add positions, total value. |
| P061 | Event Audit Trail Pattern | Log every change with user/time/old/new. |
| P062 | Ribbon Button Installer Pattern | Add button shape that runs macro. |
| P063 | Add-In Structure Pattern | How to build .xlam add-in. |
| P064 | Error Log System | Central error handler writes log file/sheet. |
| P065 | Array Processor 100k Rows | Process big data in memory array, fast. |
| P066 | Fuzzy Matching | Find similar names using Levenshtein distance. |
| P067 | Monte Carlo Simulation | Simulate 10000 loss scenarios, average + percentile. |
| P068 | Black-Scholes Option Pricing | Call option price formula. |
| P069 | VaR Calculation | Historical Value at Risk 95/99%. |
| P070 | CAT AAL EP Curve Calculator | AAL and exceedance probability from year losses. |
| P071 | Reinsurance Layer Loss Calculator | Ceded loss for excess-of-loss layer. |
| P072 | Fuzzy Dedupe | Flag near-duplicate names. |
| P073 | Scheduler OnTime | Run macro after 10 seconds / daily pattern. |
| P074 | Progress Bar Pattern | StatusBar progress during long loop. |
| P075 | Recursion Folder Tree Pattern | Recursive subfolder listing pattern. |

## Expert / Professional (P076-P100) — `04_Expert_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P076 | ETL Pipeline Pattern | Extract CSV, transform clean, load summary. |
| P077 | Data Quality Framework | Rule engine: missing, range, format checks with score. |
| P078 | Reconciliation Engine | Match two datasets by key, report breaks. |
| P079 | Reporting Automation Suite | One click: clean, summary, chart, PDF, log. |
| P080 | Dashboard With Slicers Pattern | Table + Pivot + Slicer pattern. |
| P081 | Scenario Stress Testing Engine | Base/bull/bear loss scenarios. |
| P082 | Portfolio Optimisation Solver Pattern | Solver max return with risk constraint pattern. |
| P083 | Backtesting Pattern | Strategy returns vs benchmark, hit ratio. |
| P084 | Fraud Detection Rules Engine | Flag high amount, night time, duplicate transactions. |
| P085 | Credit Scoring Model | Points for income, age, credit history -> approve/reject. |
| P086 | Churn Logistic Regression VBA | Logistic probability from coefficients. |
| P087 | K-Means Clustering VBA | Cluster points into 2 groups iterative. |
| P088 | Linear Regression VBA | Slope intercept R2 from data. |
| P089 | Decision Tree Simple | Nested If tree classifier. |
| P090 | Time Series Forecast | Moving average + exponential smoothing. |
| P091 | Encryption Caesar XOR Pattern | Simple text encryption demo, not for real security. |
| P092 | Compression RLE | Run-length encoding AAABBC -> A3B2C1. |
| P093 | Audit Security Log | Hash-chain log tamper detection pattern. |
| P094 | Multi-Workbook Consolidator Pattern | Open each file, copy data, close. |
| P095 | Template Generator | Create formatted report template workbook sheets. |
| P096 | Unit Test Framework VBA | AssertEqual tests with pass/fail report. |
| P097 | Deployment Version Checker | Check workbook version, warn if old. |
| P098 | Genetic Algorithm Optimiser | Evolve solutions to maximise function. |
| P099 | Neural Network Perceptron VBA | Single neuron train AND gate. |
| P100 | Capstone Professional Automation System | Complete system blueprint combining all 99 projects. |


## Batch 2 (P101-P200) — more projects, new topics

### Beginner 2 (P101-P125) — `05_Beginner_Projects_2.bas`

| No | Project | What it does |
|---|---|---|
| P101 | Leap Year Checker | Checks if a year is a leap year. |
| P102 | Prime Number Checker | Checks if a number is prime. |
| P103 | Factorial Calculator | Calculates n! = 1 x 2 x ... x n. |
| P104 | Fibonacci Series | Prints first 15 Fibonacci numbers. |
| P105 | Palindrome Checker | Checks if text reads same forward and backward. |
| P106 | Vowel And Consonant Counter | Counts vowels and consonants in text. |
| P107 | Unit Converters | Converts km/miles, kg/pounds, litres/gallons. |
| P108 | Tip And Bill Splitter | Splits restaurant bill plus tip between people. |
| P109 | Discount Calculator | Applies slab discount based on purchase amount. |
| P110 | Marks Percentage And Division | Calculates percentage and division from 5 subjects. |
| P111 | Multiplication Table | Writes multiplication table of a number. |
| P112 | Star Pattern Printer | Prints triangle star pattern in cells. |
| P113 | Reverse String And Words | Reverses a string and reverses word order. |
| P114 | Word Frequency Simple | Counts how many times each word appears. |
| P115 | Max Min Average Finder | Finds max, min, average, second max from list. |
| P116 | Odd Even Sorter | Separates numbers into odd and even lists. |
| P117 | Alphabet Frequency | Counts each letter A-Z in text. |
| P118 | Date Adder | Adds days/months/years to a date. |
| P119 | Working Days Calculator | Counts working days between two dates. |
| P120 | Countdown To Event | Days/hours left until a target date. |
| P121 | Simple Interest Calculator | SI = P x R x T / 100. |
| P122 | Compound Interest Calculator | Year-wise compound growth table. |
| P123 | Area And Volume Calculators | Area of circle/rectangle/triangle, volume of box. |
| P124 | Number To Words Simple | Converts number up to 999 into English words. |
| P125 | Guess The Number Game | Computer picks number, user guesses with hints. |

### Intermediate 2 (P126-P150) — `06_Intermediate_Projects_2.bas`

| No | Project | What it does |
|---|---|---|
| P126 | Bank Statement Analyser | Summarises credits/debits and closing balance. |
| P127 | Expense Tracker By Category | Totals expenses per category with share percent. |
| P128 | Budget Vs Actual Variance | Compares budget and actual with variance percent. |
| P129 | Inventory Reorder Tracker | Flags items below reorder level. |
| P130 | Employee Leave Tracker | Calculates leave balance per employee. |
| P131 | Sales Commission Calculator | Slab commission on sales amount. |
| P132 | India Income Tax Slab Pattern | Estimates tax using slab pattern (illustrative). |
| P133 | GST Invoice Generator | Creates invoice with CGST/SGST split. |
| P134 | Stock Portfolio Tracker Pattern | Profit/loss per holding and total return. |
| P135 | SIP Goal Calculator | Monthly SIP needed for a future goal. |
| P136 | Retirement Corpus Calculator | Corpus needed and SIP for retirement. |
| P137 | Rent Vs Buy Comparison | Compares 10-year rent paid vs EMI paid. |
| P138 | Break-Even Analysis | Units needed to cover fixed cost. |
| P139 | ABC Inventory Analysis | Classifies items A/B/C by value share. |
| P140 | Pareto Analysis | 80/20 analysis of defect causes. |
| P141 | RFM Customer Analysis | Recency Frequency Monetary scoring. |
| P142 | NPS Calculator | Net Promoter Score from survey ratings. |
| P143 | Survey Analyser | Average rating and percent satisfied. |
| P144 | Sentiment Word Counter | Positive vs negative word sentiment. |
| P145 | Email List Cleaner | Validates and dedupes email list. |
| P146 | Indian Mobile Validator | Validates 10-digit mobile starting 6-9. |
| P147 | PAN Format Validator | Checks PAN format AAAAA9999A (format only). |
| P148 | IFSC Format Validator | Checks IFSC format AAAA0XXXXXX. |
| P149 | Cohort Retention Table | Retention percent by signup cohort. |
| P150 | Churn Risk Flagging | Flags customers inactive 90+ days. |

### Advanced 2 (P151-P175) — `07_Advanced_Projects_2.bas`

| No | Project | What it does |
|---|---|---|
| P151 | Option Greeks Calculator | Delta/Gamma/Theta/Vega pattern for call option. |
| P152 | Bond Price YTM Duration | Bond price, duration from cashflows. |
| P153 | Yield Curve Interpolation | Linear interpolation of yield for any maturity. |
| P154 | Portfolio Variance Covariance | Two-asset portfolio risk. |
| P155 | Sharpe Ratio Calculator | Risk-adjusted return of portfolio. |
| P156 | Efficient Frontier Random Portfolios | Random weights, return vs risk scatter data. |
| P157 | Loan Default Probability | Logistic PD from borrower features. |
| P158 | Insurance Frequency Severity Pricing | Pure premium = frequency x severity. |
| P159 | Chain Ladder Reserving | Projects ultimate claims from triangle. |
| P160 | Bornhuetter Ferguson Method | Ultimate = actual + expected unreported. |
| P161 | Exposure Curve And PML | Loss ratio at return periods, PML estimate. |
| P162 | Deductible Limit Loss Calculator | Ground-up to insurer loss after deductible/limit. |
| P163 | Reinstatement Premium Calculator | Premium to reinstate reinsurance limit after loss. |
| P164 | Hurricane Wind Damage Function | Damage ratio rises with wind speed cubed pattern. |
| P165 | Flood Depth Damage Calculator | Damage by water depth in feet. |
| P166 | Earthquake Magnitude Energy | Energy release grows 31.6x per magnitude. |
| P167 | Climate Scenario Loss Uplift | Applies climate uplift factors to AAL. |
| P168 | Carbon Footprint Calculator | CO2 from electricity, travel, fuel. |
| P169 | AB Test Significance | Two-proportion z-test for conversion. |
| P170 | Chi Square Test VBA | Independence test for contingency table. |
| P171 | One Way ANOVA VBA | Compares means of 3 groups. |
| P172 | Correlation Matrix Builder | Pairwise correlation of 3 variables. |
| P173 | PCA Power Iteration Pattern | First principal component direction pattern. |
| P174 | Gradient Descent Optimiser | Minimises quadratic function step by step. |
| P175 | Bootstrap Confidence Interval | Resamples data to estimate mean uncertainty. |

### Expert 2 (P176-P200) — `08_Expert_Projects_2.bas`

| No | Project | What it does |
|---|---|---|
| P176 | MA Crossover Backtest | Buy when fast MA crosses above slow MA. |
| P177 | RSI And MACD Calculator | Momentum indicators from price series. |
| P178 | Candlestick Pattern Detector | Detects doji, hammer, engulfing patterns. |
| P179 | Order Book Simulator | Matches buy/sell orders at best prices. |
| P180 | Market Making Simulator | Quotes bid/ask spread and earns spread. |
| P181 | Credit VaR Portfolio | Expected loss and unexpected loss pattern. |
| P182 | Operational Risk LDA Pattern | Frequency x severity loss distribution aggregate. |
| P183 | Liquidity Coverage Ratio | LCR = HQLA / net cash outflows 30 days. |
| P184 | Capital Adequacy Ratio | CAR = capital / risk weighted assets. |
| P185 | IFRS17 CSM Simplified Pattern | Contractual service margin release pattern. |
| P186 | Solvency II SCR Pattern | Aggregates risk modules with correlation. |
| P187 | Reinsurance Optimisation Pattern | Tests retentions for best net result. |
| P188 | Cat Bond Pricing Pattern | Coupon = risk-free + expected loss multiple. |
| P189 | Parametric Insurance Trigger | Payout by wind speed trigger, no loss adjustment. |
| P190 | Telematics Driving Score | Score from speed, braking, night driving. |
| P191 | Anomaly Detection ZScore IQR | Flags outliers by z-score and IQR. |
| P192 | Recommendation Cosine Similarity | Recommends similar items by vector similarity. |
| P193 | TF IDF Text Mining Pattern | Term frequency inverse document frequency. |
| P194 | Rule Based Chatbot VBA | Answers questions by keyword matching. |
| P195 | Sudoku Solver Backtracking | Solves Sudoku by recursion and backtracking. |
| P196 | Tic Tac Toe Logic | Win detection for 3x3 board. |
| P197 | Minesweeper Board Generator | Places mines and counts neighbours. |
| P198 | Image Pixel Processor Pattern | Grayscale and threshold pattern on pixel values. |
| P199 | Fraud Network Graph Pattern | Finds accounts sharing phone/device. |
| P200 | Capstone Batch2 Automation Suite | Menu combining Batch 2 highlights. |

Learning path Batch 2: Week 5 P101-P125, Week 6 P126-P150, Week 7 P151-P175, Week 8 P176-P200.

### Advanced 3 (P201-P250) — `09_Advanced_Projects_3.bas`

| No | Project | What it does |
|---|---|---|
| P201 | Vasicek Interest Rate Simulation | Simulates mean-reverting short rates. |
| P202 | Hull White Pattern | One-factor Hull-White style rate tree pattern. |
| P203 | Heston Stochastic Volatility Pattern | Simulates price with random volatility. |
| P204 | SABR Volatility Pattern | SABR implied vol approximation (Hagan). |
| P205 | Binomial Tree American Option | Prices American put with early exercise. |
| P206 | Trinomial Tree Option | Three-branch tree option pricing. |
| P207 | Finite Difference PDE Pattern | Explicit FD grid for Black-Scholes PDE. |
| P208 | Antithetic Variate Monte Carlo | Variance reduction using mirrored shocks. |
| P209 | Control Variate Monte Carlo | Uses known-mean control to cut variance. |
| P210 | Halton Quasi Random Sequence | Low-discrepancy Halton numbers. |
| P211 | Gaussian Copula Simulation | Correlated defaults/losses via Gaussian copula. |
| P212 | Student t Copula Pattern | Heavy-tail dependence pattern. |
| P213 | EVT GPD Tail Fit Pattern | Generalised Pareto tail for extreme losses. |
| P214 | Peaks Over Threshold Return Level | 100-year return level from GPD. |
| P215 | Panjer Recursion Aggregate Loss | Aggregate loss distribution by Panjer recursion. |
| P216 | Compound Poisson Simulation | Frequency x severity aggregate simulation. |
| P217 | Ruin Probability Simulation | Insurer ruin over 10 years simulation. |
| P218 | Buhlmann Credibility | Credibility premium Z*experience+(1-Z)*manual. |
| P219 | GLM Poisson IRLS Pattern | Poisson GLM one IRLS iteration pattern. |
| P220 | Tweedie Pricing Pattern | Pure premium = frequency x severity (Tweedie). |
| P221 | Kaplan Meier Survival | Survival curve estimator. |
| P222 | Cox Proportional Hazards Pattern | Hazard ratio from Cox model pattern. |
| P223 | Markov Chain Credit Migration | Rating migration matrix power. |
| P224 | Merton Structural Default | Default probability from asset value model. |
| P225 | CDS Pricing Pattern | CDS spread from hazard rate pattern. |
| P226 | Interest Rate Swap Pricing | Fixed vs floating leg valuation. |
| P227 | Swaption Black Formula | Payer swaption Black-76 price. |
| P228 | Cap Floor Pricing Pattern | Interest rate cap as strip of caplets. |
| P229 | FX Option Garman Kohlhagen | FX call with two interest rates. |
| P230 | Barrier Option Monte Carlo | Down-and-out call simulation. |
| P231 | Asian Option Monte Carlo | Average-price Asian call. |
| P232 | Lookback And Digital Options | Lookback max payoff and digital binary. |
| P233 | Basket Rainbow Option Pattern | Best-of two assets payoff simulation. |
| P234 | Volatility Smile Fitting | Quadratic smile fit to implied vols. |
| P235 | Implied Volatility Newton | Solve implied vol by Newton-Raphson. |
| P236 | Greeks Finite Difference | Delta/gamma/vega by bump-and-reprice. |
| P237 | Delta Hedging Simulation | Hedge option with stock rebalancing. |
| P238 | ALM Cashflow Matching | Match asset cashflows to liabilities. |
| P239 | DV01 Key Rate Duration | DV01 and key-rate sensitivities. |
| P240 | OAS Pattern | Option-adjusted spread pattern. |
| P241 | CLO Waterfall Pattern | Tranche waterfall cash allocation. |
| P242 | Securitisation Tranche Loss | Tranche loss from pool loss attachment/detachment. |
| P243 | IRRBB EVE NII Shock | Interest rate risk in banking book shocks. |
| P244 | RAROC Economic Capital | Risk-adjusted return on capital. |
| P245 | Euler Capital Allocation | Allocate capital by marginal contribution. |
| P246 | Expected Shortfall Backtest | ES/TVaR from loss array. |
| P247 | Kupiec VaR Backtest | Tests VaR exception rate. |
| P248 | GARCH Volatility Forecast | GARCH(1,1) variance recursion. |
| P249 | Kalman Filter Tracker | Tracks hidden state from noisy observations. |
| P250 | Bayesian Beta Binomial Update | Posterior default rate updating. |

### Expert 3 (P251-P300) — `10_Expert_Projects_3.bas`

| No | Project | What it does |
|---|---|---|
| P251 | MCMC Metropolis Sampler | Samples posterior by Metropolis-Hastings. |
| P252 | Simulated Annealing Optimiser | Global optimisation by annealing. |
| P253 | Particle Swarm Optimisation | Swarm search for minimum. |
| P254 | Dynamic Programming Knapsack | 0/1 knapsack DP table. |
| P255 | Dijkstra Shortest Path | Shortest path in graph. |
| P256 | EOQ Newsvendor Inventory | Optimal order quantity models. |
| P257 | Queueing MM1 Model | Waiting time in M/M/1 queue. |
| P258 | Weibull Reliability | Failure probability Weibull distribution. |
| P259 | SPC Control Chart Limits | Statistical process control limits. |
| P260 | DOE Factorial Design | 2-level factorial effects. |
| P261 | AHP Decision Matrix | Analytic hierarchy process weights. |
| P262 | TOPSIS Ranking | Multi-criteria ranking by ideal distance. |
| P263 | Fuzzy Logic Controller | Fuzzy membership and rule output. |
| P264 | MLP Backprop Neural Net | One hidden layer network training. |
| P265 | CNN Convolution Toy | 2D convolution filter on pixel grid. |
| P266 | Transformer Attention Toy | Self-attention weights calculation. |
| P267 | Q Learning Gridworld | Reinforcement learning Q-table update. |
| P268 | Huffman Coding Pattern | Variable length prefix codes. |
| P269 | Sorting Algorithms All | Bubble, selection, insertion sort compare. |
| P270 | QuickSort Recursive | Recursive quicksort implementation. |
| P271 | Binary Search And Hash Table | Binary search + simple hash table. |
| P272 | Stack Queue Linked List Pattern | Stack/queue using arrays pattern. |
| P273 | Binary Search Tree Pattern | BST insert and inorder traversal pattern. |
| P274 | Graph BFS DFS | Breadth/depth first traversal. |
| P275 | Union Find Disjoint Set | Union-find with path compression pattern. |
| P276 | Fenwick Segment Tree Pattern | Range sum queries fast. |
| P277 | RSA Toy Encryption | RSA key generation toy example. |
| P278 | Barcode Code39 Pattern | Code39 barcode pattern encoding. |
| P279 | Reverse Stress Test | Find shock that breaks capital. |
| P280 | Regime Switching Model | Two-state Markov regime simulation. |
| P281 | EWMA Volatility RiskMetrics | Exponentially weighted volatility. |
| P282 | Particle Filter Pattern | Sequential Monte Carlo tracking pattern. |
| P283 | Differential Evolution Optimiser | Population-based global optimisation. |
| P284 | Tabu Search Pattern | Local search with memory tabu list. |
| P285 | Scheduling Optimisation Pattern | Job sequencing by shortest processing time. |
| P286 | Six Sigma DPMO Calculator | Defects per million and sigma level. |
| P287 | Shapley Value Allocation | Fair allocation by marginal contributions. |
| P288 | FTP Funds Transfer Pricing | Internal bank pricing of deposits/loans. |
| P289 | Liquidity NSFR Calculator | Net stable funding ratio. |
| P290 | MBS Prepayment Pattern | Mortgage prepayment CPR pattern. |
| P291 | Convexity Adjustment Pattern | Futures vs forward rate adjustment. |
| P292 | Immunisation Duration Convexity | Bond portfolio immunisation check. |
| P293 | Portfolio Insurance CPPI | Constant proportion portfolio insurance. |
| P294 | Christoffersen Independence Test | VaR exceptions clustering test pattern. |
| P295 | Scenario Generator Correlated | Correlated macro scenarios via Cholesky. |
| P296 | Credibility Bonus Malus | Bonus-malus premium scale pattern. |
| P297 | GAM Spline Pattern | Smooth effect via spline basis pattern. |
| P298 | Survival Cox Baseline Pattern | Baseline survival with covariates. |
| P299 | Aggregate FFT Pattern | FFT aggregate loss concept pattern. |
| P300 | Capstone Advanced Quant Suite | Menu combining Batch 3 highlights. |

### Data Analysis (P301-P350) — `11_DataAnalysis_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P301 | EDA Profiler | Profiles columns: count, missing, mean, min, max. |
| P302 | Missing Value Imputer | Median/mode imputation for missing data. |
| P303 | Outlier Detector IQR Z MAD | Three outlier methods compared. |
| P304 | Duplicate Analyser | Counts exact and key duplicates. |
| P305 | Data Type Inference | Infers numeric/date/text per column. |
| P306 | Descriptive Stats Full | Mean median mode SD quartiles range. |
| P307 | Skewness Kurtosis | Distribution shape measures. |
| P308 | Normality Jarque Bera Test | Tests if data is normal. |
| P309 | Correlation Pearson Spearman | Linear and rank correlation. |
| P310 | Crosstab Chi Square Test | Association between two categories. |
| P311 | ANOVA One Way | Compare means of 3+ groups. |
| P312 | T Test Paired Unpaired | Mean difference significance. |
| P313 | Mann Whitney U Test | Non-parametric rank test. |
| P314 | Proportion Test | Compare two conversion rates. |
| P315 | Regression Diagnostics Residuals | Residual analysis for regression. |
| P316 | VIF Multicollinearity | Variance inflation factor check. |
| P317 | Durbin Watson Autocorrelation | Residual autocorrelation test. |
| P318 | Seasonality Decomposition | Trend + seasonal + residual split. |
| P319 | Holt Winters Forecast | Exponential smoothing with trend/season. |
| P320 | Cohort Retention Analysis | Cohort retention table. |
| P321 | Funnel Conversion Analysis | Stage-wise conversion drop-off. |
| P322 | Basket Analysis Apriori Pattern | Association rules support/confidence/lift. |
| P323 | Geospatial Haversine Distance | Distance between lat/lon points. |
| P324 | Price Elasticity Demand | Elasticity from price/quantity change. |
| P325 | Demand Forecast Moving Average | Weighted moving average forecast. |
| P326 | Churn EDA Pattern | Churn rate by segment analysis. |
| P327 | Fraud EDA Pattern | Fraud rate by amount band. |
| P328 | CAT Exposure EDA | TIV concentration by state/coast. |
| P329 | Loss Triangle EDA | Claims development triangle pattern. |
| P330 | KPI Tree Decomposition | Revenue = users x conversion x ticket. |
| P331 | Data Quality Scorecard | DQ score completeness/validity/uniqueness. |
| P332 | Reconciliation Analytics | Match rate and break ageing. |
| P333 | Anomaly Dashboard Pattern | Daily anomaly flags with thresholds. |
| P334 | ABN Test Multiple Variants | Compare 3 variants conversion. |
| P335 | Uplift Modelling Pattern | Treatment effect by segment. |
| P336 | Text Frequency Analysis | Word frequency from text. |
| P337 | Sentiment Lexicon Analysis | Positive/negative word scoring. |
| P338 | Covariance Matrix Builder | Covariance between assets/features. |
| P339 | Kendall Tau Pattern | Rank correlation Kendall pattern. |
| P340 | Heteroscedasticity Pattern | Breusch-Pagan concept check. |
| P341 | ADF Stationarity Pattern | Unit root test concept. |
| P342 | Inventory Forecast Safety Stock | Safety stock and reorder point. |
| P343 | Dashboard Data Model Pattern | Star schema fact/dimension pattern. |
| P344 | Percentile Benchmarking | Percentile rank benchmarking. |
| P345 | Index Number Analysis | Price index Laspeyres/Paasche. |
| P346 | Gini Coefficient Inequality | Income/concentration inequality. |
| P347 | Survival Churn Kaplan Pattern | Customer survival curve. |
| P348 | Data Profiling Regex Patterns | Pattern detection email/phone/PAN format. |
| P349 | Sampling Stratified Random | Stratified sample allocation. |
| P350 | Capstone Data Analysis Suite | Menu of P301-P349 analysis tools. |

### AI / ML (P351-P400) — `12_AI_ML_Projects.bas`

| No | Project | What it does |
|---|---|---|
| P351 | Linear Regression Gradient Descent | Fit line by gradient descent. |
| P352 | Ridge Regression Pattern | L2 regularised regression. |
| P353 | Lasso Coordinate Pattern | L1 regularisation feature selection. |
| P354 | Logistic Regression Training | Binary classifier gradient training. |
| P355 | Softmax Multiclass Pattern | Multi-class probabilities. |
| P356 | Naive Bayes Gaussian | Probabilistic classifier. |
| P357 | KNN Classifier Regressor | k-nearest neighbours prediction. |
| P358 | Decision Tree CART Split | Best split by Gini impurity. |
| P359 | Random Forest Bagging Pattern | Bagged trees voting pattern. |
| P360 | Gradient Boosting Stumps | Boosting residuals with stumps. |
| P361 | AdaBoost Pattern | Adaptive boosting weights. |
| P362 | SVM Margin Pattern | Support vector machine margin. |
| P363 | Perceptron Classifier | Single neuron learning rule. |
| P364 | Autoencoder Toy Pattern | Compress and reconstruct data. |
| P365 | KMeans Clustering Full | Cluster points by distance to centroids. |
| P366 | Hierarchical Clustering Pattern | Agglomerative merging dendrogram. |
| P367 | DBSCAN Density Clustering Pattern | Density-based clusters + noise. |
| P368 | Gaussian Mixture EM Pattern | Soft clustering EM algorithm. |
| P369 | PCA Dimensionality Reduction | Principal components variance explained. |
| P370 | Feature Selection Filter Wrapper | Select best features by correlation. |
| P371 | Encoding OneHot Target | Categorical encoding methods. |
| P372 | Scaling Normalisation | Standardise and min-max scale. |
| P373 | Train Test Split Stratified | Stratified split preserving class ratio. |
| P374 | Cross Validation KFold | K-fold CV score estimation. |
| P375 | Hyperparameter Grid Search | Search learning rate/depth grid. |
| P376 | Metrics Confusion ROC AUC F1 | Classification metrics full set. |
| P377 | Calibration Platt Scaling | Calibrate predicted probabilities. |
| P378 | Threshold Optimisation | Best cutoff by business cost. |
| P379 | SMOTE Imbalance Pattern | Synthetic minority oversampling. |
| P380 | Collaborative Filtering | User-item recommendation pattern. |
| P381 | Matrix Factorisation SVD Pattern | Latent factor recommendation. |
| P382 | NLP Tokeniser Stopwords Stemming | Text preprocessing pipeline. |
| P383 | Word Embeddings Cosine | Semantic similarity by vectors. |
| P384 | Chatbot Intent Naive Bayes | Intent classification pattern. |
| P385 | Image Template Matching | Template matching pixel difference. |
| P386 | AR Time Series Model | Autoregressive AR(1) forecast. |
| P387 | LSTM Cell Toy Forward | LSTM gates forward pass toy. |
| P388 | Genetic Algorithm ML | Evolutionary optimisation for ML. |
| P389 | Bayesian Optimisation Pattern | Surrogate model hyperparameter search. |
| P390 | Permutation Importance SHAP Pattern | Model explainability importance. |
| P391 | Partial Dependence Plot Data | Feature effect curve data. |
| P392 | Model Drift PSI Monitoring | Population stability index drift. |
| P393 | MLOps Pattern VBA | Model lifecycle checklist pattern. |
| P394 | Isolation Forest Pattern | Anomaly isolation concept. |
| P395 | Association Rule Mining Full | Support confidence lift table. |
| P396 | Customer Lifetime Value ML Pattern | CLV prediction pattern. |
| P397 | Credit Scoring Scorecard | Points-based credit scorecard. |
| P398 | Fraud Detection Rules ML Hybrid | Rules + ML score combined. |
| P399 | CAT Loss Prediction ML Pattern | ML loss prediction features pattern. |
| P400 | Capstone AI ML Suite | Menu of P301-P399 DA/AI/ML tools. |

Learning path Batch 3: Weeks 9-10 P201-P300. Batch 4: Week 11 P301-P350 Data Analysis, Week 12 P351-P400 AI/ML.

## Learning path
- Week 1: P001-P025 type every project yourself.
- Week 2: P026-P050, connect each to your CAT/banking work.
- Week 3: P051-P075, focus P057 SQL, P066 fuzzy, P067 Monte Carlo, P070 AAL/EP.
- Week 4: P076-P100, build capstone P100 combining everything.
- Weeks 5-8: P101-P200. Weeks 9-10: P201-P300 advanced quant/risk. Week 11: P301-P350 data analysis. Week 12: P351-P400 AI/ML, capstone P400.
