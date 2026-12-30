# VBA Macro for Excel — Complete Basic to Expert Package

For **Amit Dey**. Simple English. Banking, CAT modelling and exposure-data examples.
Goal: answer any VBA interview question, basic to very complex, and build professional
automation in Excel with confidence.

> GitHub cannot store a ready `.xlsm` binary here, so this package gives you all the
> **code as text files** (`.bas` modules, `.cls` class modules, UserForm code, guides,
> sample CSV). You import/paste them into Excel once, save as `.xlsm`, and your macro
> workbook is ready. Steps below.

---

## 1. Folder map

| Folder | What is inside |
|---|---|
| `01_Modules` | 12 modules, beginner → expert: basics, ranges, loops, arrays, strings/dates, workbook/file, formatting, formulas/pivot/charts, data analysis, error handling, advanced (API, RegEx, JSON, events, classes, performance), banking/CAT examples. Plus `clsExposureRecord.cls` class module. |
| `02_UserForms` | Step-by-step UserForm creation guide + code for `frmMain`, `frmFilePicker`, all controls, validation, dynamic controls, modeless forms. |
| `03_Web_Scraping` | Web scraping guide + `modWebScraping.bas`: WinHttp/XMLHTTP, HTML parsing, tables to sheet, pagination, JSON API GET/POST, cookies, ethics. |
| `04_SQL_Server` | SQL Server guide + `modSQLServer.bas`: ADODB connection, Recordset, Command, parameters, stored procedures, CRUD, transactions, bulk CSV import. |
| `05_Sample_Project` | Complete sample project: UserForm button → select Excel/CSV → load, clean, summarise, advanced charts, conditional formatting, export report. Includes `sample_data.csv`. |
| `06_Interview_QA` | 110 interview questions with answers, basic → very complex, plus cheat sheet. |
| `07_Syntax_Reference` | **Descriptive syntax reference:** every keyword/statement/function explained — what it is, why use it, when use it, example, common mistake. Covers `Option Explicit`, `Dim`, `Sub`/`End Sub`, `Debug.Print` vs `Print #`, all control flow, operators, data types, built-in functions, Excel objects/events and errors. Includes `15_Syntax_Demos.bas` with 15 runnable demo Subs. **Expanded:** `03` full Excel object model (Application/Workbook/Worksheet/Range/Chart/Pivot/Table/Shape/Validation/Name/Sort/Filter), `04` all worksheet functions and formulas (VLOOKUP/XLOOKUP/INDEX-MATCH/SUMIFS, A1 vs R1C1, $ refs, structured references), `05` every UserForm control, `06` all constants/enums/error numbers, `07` ADODB/web/helper objects (Connection/Recordset/Command, XMLHTTP, HTMLDocument, FileSystemObject, Dictionary, RegExp), plus `16_Object_Model_Demos.bas` with 20 runnable demos. Start here if any single word of code confuses you. |
| `08_Libraries_References` | **VBA libraries guide:** VBA has no pip — References are the libraries. `00_VBA_Libraries_Guide.md`: Tools > References step-by-step, early vs late binding, `CreateObject`/`GetObject`, ProgID table, MISSING reference fix, version and 32/64-bit issues, security, add-ins (.xlam), Power Query/Power Pivot/Office Scripts/Python in Excel, Python library → VBA equivalent table. `01_Libraries_Descriptive.md`: every library descriptively (Scripting Runtime, ADODB/ADOX, MSXML2, RegExp, Outlook, Word, PowerPoint, Access, Internet Controls legacy warning, WinHttp, Shell32/WScript.Shell, ADODB.Stream, MSForms, Solver/Analysis ToolPak, Office FileDialog, CDO, WMI) with reference name, ProgID, what/why/when, early + late examples, common mistakes. Plus `17_Libraries_Demos.bas` with 13 safe late-binding demos. |
| `09_Projects_Beginner_To_Expert` | **400 projects P001-P400** (Batch 1-2: Beginner-Expert P001-P200; Batch 3: Advanced/Expert quant/risk/AI P201-P300; Batch 4: Data Analysis + AI/ML P301-P400), simplest to most complex. Every project fully commented: WHAT it does, WHY useful, HOW it works step-by-step, inline line explanations. Includes EMI, reconciliation, DQ checker, pivot/chart/dashboard, UserForm CRUD, web scraping/SQL patterns, Monte Carlo, Black-Scholes, VaR, CAT AAL/EP, reinsurance layer, ETL, DQ framework, recon engine, ML in VBA (logistic, k-means, regression, perceptron), capstone system. Index README lists all 400. Batch 3 adds stochastic rates, exotic options, copulas, EVT/Panjer, credit/ALM/risk, MCMC/optimisation/data structures. Batch 4 adds EDA/statistics/forecasting/CAT analytics and full ML: regression, trees, boosting, clustering, PCA, NLP, recommender, explainability, drift. |

## 2. Setup in Excel (do once)

1. Open Excel → **File > Options > Customize Ribbon** → tick **Developer** → OK.
2. Save your workbook as **Excel Macro-Enabled Workbook (.xlsm)**:
   File > Save As > type `.xlsm`. (`.xlsx` deletes macros.)
3. Press **Alt+F11** to open the VBA Editor.
4. **Import a module:** in VBA Editor, **File > Import File…** → choose a `.bas` file
   from `01_Modules`. It appears under **Modules**. Same for `.cls` (Class Modules).
5. **Create a UserForm:** VBA Editor > **Insert > UserForm**. Draw controls from the
   Toolbox, rename them in the Properties window (F4), double-click the form to open
   its code window, delete anything there, paste the matching `.frm.txt` code.
   Full step-by-step in `02_UserForms/00_UserForm_Creation_Guide.md`.
6. **References** (VBA Editor > Tools > References), tick when needed:
   - Microsoft ActiveX Data Objects 6.1 Library (SQL Server, early binding)
   - Microsoft Scripting Runtime (Dictionary, FileSystemObject)
   - Microsoft HTML Object Library (web scraping HTMLDocument)
   - Microsoft WinHTTP Services (web scraping)
   - Microsoft VBScript Regular Expressions 5.5 (RegEx)
   Code in this package mostly uses **late binding** (`CreateObject`), so it runs
   even without references. References give IntelliSense while learning.
7. Run a macro: **Alt+F8**, choose macro, Run. Or place cursor inside a `Sub` in the
   editor and press **F5**.

## 3. Macro security

- Only enable macros in files you trust. Your own `.xlsm` is fine.
- File > Options > Trust Center > Trust Center Settings > Macro Settings:
  choose **Disable all macros with notification** (safe default).
- Never put real passwords in code. SQL examples use placeholders like
  `YOUR_SERVER` — replace in your own copy, prefer Windows Authentication.

## 4. Learning roadmap (4 weeks)

- **Week 0 (syntax foundation):** Read `07_Syntax_Reference/00_Syntax_Reference_Guide.md`
  and run each demo in `15_Syntax_Demos.bas` (F5, watch Immediate Window Ctrl+G).
  Every word explained: `Option Explicit`, `Dim`, `Sub`, `End Sub`, `Print`, and all the rest.
- **Week 1:** Modules 01–03. Variables, ranges, loops, conditions. Type every example.
- **Week 2:** Modules 04–07 + UserForm guide. Arrays, Dictionary, strings, files, formatting. Build `frmMain`.
- **Week 3:** Modules 08–10 + Sample Project. Pivot, charts, data analysis, error handling. Run the sample project end to end.
- **Week 4:** Module 11–12, Web Scraping, SQL Server, Interview Q&A. Advanced topics, then revise Q&A aloud.
- **Projects (after modules):** Work through `09_Projects_Beginner_To_Expert` P001-P400 in order, 5-10 per day, reading comments first.
- **Libraries (any week, 1 evening):** Read `08_Libraries_References/00_VBA_Libraries_Guide.md`
  (early vs late binding until automatic), skim `01_Libraries_Descriptive.md`,
  run each demo in `17_Libraries_Demos.bas`. Rule: develop early-bound, ship late-bound.

Daily rule: 1 module, type code yourself, change values, break it, fix it.
Interview rule: explain *what, why, example* for every answer.

## 5. Object hierarchy (memorise)

```
Application (Excel)
 └─ Workbook (.xlsm file)
     └─ Worksheet (sheet)
         └─ Range (cells)
             └─ Cell (single Range)
UserForm └─ Controls (TextBox, ComboBox, ListBox, CommandButton…)
```

## 6. Professional rules used in all code here

- `Option Explicit` at top of every module (forces variable declaration).
- Meaningful names: `wsData`, `lngLastRow`, `strFilePath`, `dblTotalLoss`.
- Error handler in every important procedure (`On Error GoTo ErrHandler`).
- Turn off `ScreenUpdating`/`Calculation` for speed, always restore in cleanup.
- Work with arrays in memory for large data, not cell-by-cell loops.
- Comment *why*, not only *what*.

Start with `01_Modules/01_Basics.bas`. Good luck, Amit — you will become expert step by step.
