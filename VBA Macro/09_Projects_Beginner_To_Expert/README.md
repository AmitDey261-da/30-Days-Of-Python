# VBA Projects — Beginner to Expert (100 Projects)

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
This collection contains **100 complete projects** (25 per level), numbered P001-P100.
100 quality explained projects will teach more than thousands of copy-paste snippets.

## Files
- `01_Beginner_Projects.bas` — P001-P025
- `02_Intermediate_Projects.bas` — P026-P050
- `03_Advanced_Projects.bas` — P051-P075
- `04_Expert_Projects.bas` — P076-P100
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

## Learning path
- Week 1: P001-P025 type every project yourself.
- Week 2: P026-P050, connect each to your CAT/banking work.
- Week 3: P051-P075, focus P057 SQL, P066 fuzzy, P067 Monte Carlo, P070 AAL/EP.
- Week 4: P076-P100, build capstone P100 combining everything.
