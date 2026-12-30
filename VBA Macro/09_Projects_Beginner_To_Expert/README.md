# VBA Projects — Beginner to Expert (200 Projects)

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
This collection contains **200 complete projects** (50 per level), numbered P001-P200 in two batches.
200 quality explained projects will teach more than thousands of copy-paste snippets.

## Files
- `01_Beginner_Projects.bas` — P001-P025
- `02_Intermediate_Projects.bas` — P026-P050
- `03_Advanced_Projects.bas` — P051-P075
- `04_Expert_Projects.bas` — P076-P100
- `05_Beginner_Projects_2.bas` — P101-P125
- `06_Intermediate_Projects_2.bas` — P126-P150
- `07_Advanced_Projects_2.bas` — P151-P175
- `08_Expert_Projects_2.bas` — P176-P200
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

## Learning path
- Week 1: P001-P025 type every project yourself.
- Week 2: P026-P050, connect each to your CAT/banking work.
- Week 3: P051-P075, focus P057 SQL, P066 fuzzy, P067 Monte Carlo, P070 AAL/EP.
- Week 4: P076-P100, build capstone P100 combining everything.
