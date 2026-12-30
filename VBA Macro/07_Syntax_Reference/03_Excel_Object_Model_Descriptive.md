# 03 — Excel Object Model, Descriptive: Every Object, Property and Method

For Amit. Simple English. For each item: **What** it is, **Why** use it, **When** use it,
**Example**, **Common mistake**.

The hierarchy to memorise:

```
Application (Excel itself)
 └─ Workbook (one .xlsm file)        Workbooks = all open files
     └─ Worksheet (one sheet)        Worksheets = all sheets
         └─ Range (cells)            Range("A1"), Cells(1,1)
             └─ one cell is also a Range
```

Golden rule: **qualify everything** — `ThisWorkbook.Worksheets("Data").Range("A1")`,
not just `Range("A1")` (which means "active sheet", a classic bug).

---

## 1. Application — Excel itself

| Item | What / Why / When | Example | Mistake |
|---|---|---|---|
| `Application.ScreenUpdating` | Stops screen redraw. Why: macro 5–50x faster, no flicker. When: start of any macro that changes many cells. | `Application.ScreenUpdating = False` … `= True` at end | Forgetting to turn back ON — Excel looks frozen. Always restore in error handler. |
| `Application.Calculation` | Formula calculation mode: `xlCalculationAutomatic`, `xlCalculationManual`, `xlCalculationSemiautomatic`. Why: manual stops recalc after every cell write. | `Application.Calculation = xlCalculationManual` | Leaving manual ON — user thinks formulas are broken. |
| `Application.DisplayAlerts` | Turns OFF popup warnings ("Save changes?", "Delete sheet?"). When: closing/deleting in code. | `Application.DisplayAlerts = False` | Leaving OFF hides real warnings later. |
| `Application.EnableEvents` | Turns OFF event macros (`Worksheet_Change` etc.). Why: your code writes a cell → Change event fires → writes again → infinite loop. | `Application.EnableEvents = False` | Forgetting ON again — events silently dead. |
| `Application.StatusBar` | Text in bottom-left status bar. Why: show progress "Processing row 5000/20000". | `Application.StatusBar = "Working..."` then `= False` to reset | Not resetting with `False`. |
| `Application.Cursor` | Mouse pointer: `xlWait`, `xlDefault`, `xlIBeam`, `xlNorthwestArrow`. Why: show "busy". | `Application.Cursor = xlWait` | Leaving wait cursor. |
| `Application.WorksheetFunction` | Use Excel functions in VBA: `Sum`, `VLookup`, `Max`… Why: reuse tested functions. | `dblT = Application.WorksheetFunction.Sum(ws.Range("B2:B100"))` | If function errors (no match), VBA **crashes** with run-time error 1004. Safer: `Application.VLookup(...)` returns error value you can test with `IsError`. |
| `Application.Evaluate` | Evaluate a formula string. Why: array formulas, dynamic refs. Shortcut: `[SUM(A1:A10)]`. | `v = Application.Evaluate("SUM(Data!B2:B100)")` | Slow inside loops; no IntelliSense. |
| `Application.GetOpenFilename` | Show "Open file" dialog, returns path or `False` if cancelled. Why: let user pick exposure CSV. | `vFile = Application.GetOpenFilename("CSV Files (*.csv),*.csv")` | Not checking `If vFile = False Then Exit Sub`. |
| `Application.FileDialog` | Richer dialog: `msoFileDialogFilePicker`, `msoFileDialogFolderPicker`, `msoFileDialogSaveAs`. Multi-select, filters. | See demo `Demo_FileDialog` | `.SelectedItems(1)` without checking `.Show = -1`. |
| `Application.OnTime` | Run macro at a clock time / after delay. Why: auto-refresh report at 9 AM. | `Application.OnTime Now + TimeValue("00:05:00"), "RefreshReport"` | Scheduled macro keeps workbook alive; cancel with `Schedule:=False`. |
| `Application.OnKey` | Assign macro to keyboard shortcut. | `Application.OnKey "^+R", "RunReport"` (Ctrl+Shift+R) | Not restoring: `Application.OnKey "^+R"` with no procedure. |
| `Application.Run` | Run macro by name (string), even in another workbook / add-in. | `Application.Run "OtherBook.xlsm!MyMacro", arg1` | Typo in name = error only at run time. |
| `Application.Caller` | Who called this function — the cell Range, for UDFs. Why: know which cell. | `Set rng = Application.Caller` | Using in a normal Sub — returns error. |
| `Application.Volatile` | In a UDF: recalculate every time Excel calculates (like `RAND()`, `NOW()`). | `Application.Volatile True` first line of UDF | Volatile UDF in 100k cells = very slow workbook. |
| `Application.ActiveWorkbook / ActiveSheet / ActiveCell / Selection` | Whatever user is looking at. When: only for interactive tools. | `Set ws = Application.ActiveSheet` | Using in production code — wrong sheet active = wrong data destroyed. Use `ThisWorkbook`. |
| `ThisWorkbook` | Workbook containing the code. Why: always correct file. | `ThisWorkbook.Worksheets("Data")` | Confusing with `ActiveWorkbook`. |
| `Application.Path / .Version / .UserName / .OperatingSystem` | Info about Excel/user. Why: logging, compatibility checks. | `Debug.Print Application.Version` | — |
| `Application.EnableCancelKey` | Control Esc/Ctrl+Break during macro: `xlDisabled`, `xlInterrupt`, `xlErrorHandler`. | `Application.EnableCancelKey = xlErrorHandler` | Disabling cancel in long macro traps user. |
| `Application.DisplayFormulaBar / .FormulaBarHeight` | Show/hide formula bar. | — | Cosmetic only. |
| `Application.SendKeys` | Simulate keystrokes. **Avoid** — fragile, timing bugs. Use object model instead. | — | Classic interview trap: "never use SendKeys if object model exists". |
| `Application.Quit` | Close Excel. Dangerous in shared files. | — | Unsaved work lost. |

**Speed pattern (memorise — interview favourite):**

```vba
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.EnableEvents = False
' ... your work ...
Application.EnableEvents = True
Application.Calculation = xlCalculationAutomatic
Application.ScreenUpdating = True
```

---

## 2. Workbook — one file

| Item | What / Why / When | Example | Mistake |
|---|---|---|---|
| `Workbooks.Open(Filename, ReadOnly, UpdateLinks)` | Open a file. `UpdateLinks:=0` stops link-update popup. | `Set wb = Workbooks.Open(strPath, ReadOnly:=True, UpdateLinks:=0)` | Opening already-open file creates copy prompt. Check first. |
| `Workbooks.Add` | New blank workbook. | `Set wb = Workbooks.Add` | — |
| `wb.Save` | Save in place. | `ThisWorkbook.Save` | On new workbook with no path → error. Use SaveAs. |
| `wb.SaveAs Filename, FileFormat` | Save with name/format: `xlOpenXMLWorkbookMacroEnabled` (.xlsm = 52), `xlCSV`, `xlOpenXMLWorkbook` (.xlsx). | `wb.SaveAs strPath, xlOpenXMLWorkbookMacroEnabled` | Saving macro book as .xlsx silently deletes macros. |
| `wb.SaveCopyAs` | Save a copy, keep working in original. Why: backup before big change. | `ThisWorkbook.SaveCopyAs strBackup` | — |
| `wb.Close SaveChanges` | Close file: `True/False`. | `wb.Close SaveChanges:=False` | Closing `ThisWorkbook` kills your running code. |
| `wb.Worksheets / wb.Sheets` | All sheets. `Worksheets` = only worksheets; `Sheets` also chart sheets. | `For Each ws In wb.Worksheets` | — |
| `wb.Names` | Defined names collection. Why: named ranges survive row inserts. | `wb.Names.Add "ExposureData", ws.Range("A1:F100")` | Name scope confusion (workbook vs sheet). |
| `wb.Connections` | External data connections (SQL, Power Query). Refresh: `wb.Connections("Query1").Refresh`. | `wb.RefreshAll` | Refresh is async — data not ready next line. Set `BackgroundQuery:=False`. |
| `wb.FullName / .Path / .Name / .Saved` | File path info; `Saved=False` means unsaved changes. | `If Not wb.Saved Then wb.Save` | `Path` empty for never-saved book. |
| `wb.Activate` | Bring to front. Rarely needed. | — | Activating in loops = slow. |
| `wb.Protect / .Unprotect Password` | Protect workbook structure (can't add/delete sheets). | `wb.Protect "pwd", Structure:=True` | Hard-coding real passwords — never. |
| `wb.CustomDocumentProperties` | Metadata: author, project, version. | — | — |
| `wb.VBProject` | Access to VBA code itself. Needs Trust Center "Trust access to VBA project". Why: self-documenting macros. | — | Blocked by default for security. |

---

## 3. Worksheet — one sheet

| Item | What / Why / When | Example | Mistake |
|---|---|---|---|
| `ws.Range("A1:B10")` | Cells by address. | `ws.Range("A1").Value = "Florida"` | Unqualified `Range` = active sheet. |
| `ws.Cells(row, col)` | Cell by numbers. Why: loops. `Cells(1,1)` = A1. | `ws.Cells(lngRow, 3).Value` | Swapping row/col order. |
| `ws.Rows(n) / ws.Columns(n)` | Whole row/column. | `ws.Rows(1).Font.Bold = True` | Formatting whole column = huge file. |
| `ws.UsedRange` | Rectangle of all used cells. Why: find data extent. | `lngLast = ws.UsedRange.Rows.Count` | Formatting far away inflates UsedRange. Prefer `End(xlUp)`. |
| `ws.Activate / ws.Select` | Show sheet. Almost never needed in code. | — | Select/Activate everywhere = slow, flickery, buggy. Interview red flag. |
| `ws.Visible` | `xlSheetVisible`, `xlSheetHidden`, `xlSheetVeryHidden` (only code can unhide). Why: hide config/lookup sheets. | `ws.Visible = xlSheetVeryHidden` | Hiding the only visible sheet → error. |
| `ws.Protect / ws.Unprotect` | Lock cells (only `Locked=True` cells). Options: `UserInterfaceOnly:=True` = user can't edit, **macro can** — professional trick. | `ws.Protect "pwd", UserInterfaceOnly:=True` | Protecting then macro fails to write. |
| `ws.PivotTables` | PivotTables on sheet. | `ws.PivotTables("Pivot1").RefreshTable` | Pivot cache not refreshed after data change. |
| `ws.ListObjects` | Excel Tables (Ctrl+T). Why: structured refs auto-expand. | `Set tbl = ws.ListObjects("ExposureTable")` | — |
| `ws.ChartObjects` | Embedded charts. | `ws.ChartObjects("Chart 1").Chart...` | Chart sheet vs ChartObject confusion. |
| `ws.Shapes` | Buttons, pictures, textboxes. | `ws.Shapes("btnRun").Delete` | — |
| `ws.AutoFilter` | Filter arrows. `ws.AutoFilterMode` check. | `ws.Range("A1:F1").AutoFilter Field:=2, Criteria1:="FL"` | Filtering when filter already on toggles it OFF. |
| `ws.Sort` | Sort object: `SortFields.Add`, `Header`, `Apply`. | See demo | Forgetting `Header:=xlYes` sorts header into data. |
| `ws.Name / ws.CodeName` | Tab name vs internal code name. Why: CodeName survives user renaming tab — use `Sheet1.Range` in code. | `SheetData.Range("A1")` | Using tab name user can rename → error 9. |
| `ws.Tab.Color` | Tab colour. Why: red = input, green = output convention. | `ws.Tab.Color = vbGreen` | — |
| `ws.Copy / ws.Move / ws.Delete` | Duplicate/move/delete sheet. Delete needs `DisplayAlerts=False`. | `ws.Copy After:=wb.Sheets(wb.Sheets.Count)` | Copying sheet with code copies code too. |
| `ws.PrintOut / ws.PageSetup` | Print / page setup: orientation, fit to page, headers. | `ws.PageSetup.Orientation = xlLandscape` | — |
| `ws.FreezePanes` via `ws.Application.ActiveWindow.FreezePanes` | Freeze top row. Actually `ActiveWindow.SplitRow = 1 : ActiveWindow.FreezePanes = True`. | — | Needs sheet active. |
| `ws.Hyperlinks` | Links collection. | `ws.Hyperlinks.Add ws.Range("A1"), "https://..."` | — |
| `ws.Comments / ws.ThreadedComments` | Cell notes. | — | — |

---

## 4. Range — cells (most important object)

| Item | What / Why / When | Example | Mistake |
|---|---|---|---|
| `.Value` | Cell value (number/text/date). Default property. | `v = ws.Range("B2").Value` | Reading formatted currency gives number — good. |
| `.Value2` | Raw value, no Date/Currency conversion. Why: faster, exact. Dates become serial numbers. | `arr = ws.Range("A1:F1000").Value2` | Expecting Date type, getting Double. |
| `.Text` | What user **sees** (formatted). Read-only. Why: reports "₹1,50,000". | `s = ws.Range("B2").Text` | Using Text for calculation — it's a string. Also `###` if column narrow. |
| `.Formula` | Formula in A1 English: `"=SUM(B2:B10)"`. | `ws.Range("B11").Formula = "=SUM(B2:B10)"` | Local-language formula separators; use English + commas. |
| `.FormulaR1C1` | Formula in R1C1: `"=SUM(R[-9]C:R[-1]C)"`. Why: same string fills whole column. | — | Mixing A1/R1C1 thinking. |
| `.FormulaLocal` | Formula in user's language. Avoid. | — | Breaks on other PCs. |
| `.Address` | Address string `"$A$1:$B$10"`. Options: `RowAbsolute`, `External`. | `Debug.Print rng.Address` | — |
| `.Offset(rows, cols)` | Shift range. Why: relative movement in loops. | `rng.Offset(1, 0)` = one down | Offset off sheet → error. |
| `.Resize(rows, cols)` | Change size from top-left. Why: build dynamic range. | `ws.Range("A1").Resize(lngRows, 6)` | Resize(0) error. |
| `.End(xlUp/xlDown/xlToLeft/xlToRight)` | Jump like Ctrl+Arrow. Why: **find last row** — most used pattern. | `lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row` | Gaps in data stop End(xlDown) early. Always come from bottom with xlUp. |
| `.CurrentRegion` | Data block around cell (like Ctrl+A). | `Set rng = ws.Range("A1").CurrentRegion` | Blank row/column cuts region. |
| `.EntireRow / .EntireColumn` | Whole row/column of range. | `rng.EntireRow.Delete` | Deleting entire row shifts everything. |
| `.Copy Destination` | Copy cells+format. | `ws.Range("A1:F10").Copy ws2.Range("A1")` | Clipboard copy then user presses Esc. For values use `.Value = .Value` — faster. |
| `.PasteSpecial` | Paste only values/formats/formulas: `xlPasteValues`, `xlPasteFormats`, `xlPasteFormulas`, `Transpose:=True`. | `rng.PasteSpecial xlPasteValues` | Needs Copy first; clipboard fragile. Prefer direct assignment. |
| `.Clear / .ClearContents / .ClearFormats` | Clear all / values only / formats only. | `ws.Range("A2:F1000").ClearContents` | `Clear` also removes data validation. |
| `.Delete Shift` | Delete cells, shift up/left: `xlShiftUp`. | `ws.Rows(lngRow).Delete` | Deleting in forward loop skips rows — loop **backwards**. |
| `.Insert Shift` | Insert cells/rows. | `ws.Rows(2).Insert` | Breaks formulas pointing there (they adjust). |
| `.Find(What, LookIn, LookAt, MatchCase)` | Search cells. Returns Range or Nothing. Why: locate client/state. | `Set f = ws.Columns(1).Find("FL", LookAt:=xlWhole)` | Not checking `If f Is Nothing`. Find remembers last settings — set all params. |
| `.FindNext / .FindPrevious` | Next match after Find. | Loop until back to first address. | Infinite loop if not comparing address. |
| `.Replace What, Replacement, LookAt` | Find & replace in range. | `ws.Range("A:A").Replace "N/A", "", xlWhole` | Partial replace corrupts words ("FL" inside "FLOOD"). |
| `.SpecialCells(Type)` | Special cells: `xlCellTypeBlanks`, `xlCellTypeFormulas`, `xlCellTypeConstants`, `xlCellTypeVisible` (filtered rows!), `xlCellTypeLastCell`. | `rng.SpecialCells(xlCellTypeVisible).Copy` | Error 1004 if none found — wrap On Error. |
| `Union(rng1, rng2)` / `Intersect(rng1, rng2)` | Combine / overlap ranges. Intersect returns Nothing if no overlap. | `Set u = Union(ws.Range("A1"), ws.Range("C1"))` | Intersect Nothing not checked. |
| `.Areas` | Blocks inside multi-area range. | `For Each a In rng.Areas` | — |
| `.Count / .CountLarge` | Number of cells. CountLarge for huge ranges. | `Debug.Print rng.Count` | Count overflows on whole column — use CountLarge. |
| `.Row / .Column` | Row/column number of top-left. | `lngRow = rng.Row` | — |
| `.Rows.Count / .Columns.Count` | Size of range. | — | — |
| `.Font / .Interior / .Borders / .Alignment` | Formatting: Bold, Color, Size, Name; fill; borders; HorizontalAlignment. | `rng.Font.Bold = True : rng.Interior.Color = vbYellow` | Formatting cell-by-cell in loop = slow. Format whole range once. |
| `.NumberFormat` | Display format: `"#,##0"`, `"0.00%"`, `"dd-mmm-yyyy"`, `"₹#,##0"`. | `rng.NumberFormat = "#,##0"` | NumberFormat changes display, not value. |
| `.Locked / .FormulaHidden` | Protection flags (work only when sheet protected). | — | Thinking Locked alone protects. |
| `.Merge / .UnMerge / .MergeCells` | Merge cells. **Avoid in data** — breaks sort/filter/loops. | — | Merged data range = analysis nightmare. |
| `.AutoFilter Field, Criteria1, Operator, Criteria2` | Filter data. Operators: `xlAnd`, `xlOr`, `xlFilterValues`, `xlTop10Items`. | See Worksheet above | Criteria dates need US format strings. |
| `.Sort Key1, Order1, Header` | Old-style sort. | `rng.Sort Key1:=ws.Range("B1"), Order1:=xlDescending, Header:=xlYes` | Sorting partial columns scrambles rows — sort whole table. |
| `.RemoveDuplicates Columns, Header` | Remove duplicate rows. | `rng.RemoveDuplicates Array(1,2), xlYes` | No undo. Copy first. |
| `.Subtotal / .DataConsolidate` | Subtotals / consolidate ranges. | — | — |
| `.GoalSeek / .DataTable` | What-if analysis. | `ws.Range("B10").GoalSeek Goal:=1000000, ChangingCell:=ws.Range("B2")` | — |
| `.HasFormula / .HasArray` | Cell contains formula? | — | Mixed range returns Null. |
| `.Precedents / .Dependents` | Cells formula uses / feeds. Why: audit. | — | Error if none. |
| `.Comment / .Hyperlink / .Validation / .FormatConditions` | Note / link / data validation / conditional formatting of cell. | See sections below | — |
| `.ID / .Name` | Range's defined name. | — | — |
| `.Worksheet / .Parent` | Sheet owning range. | `rng.Worksheet.Name` | — |
| `.Item(i)` / `rng(i)` | i-th cell in range. | `rng.Cells(2,3)` | — |

**Array transfer (fastest pattern — memorise):**

```vba
Dim arr As Variant
arr = ws.Range("A1:F20000").Value2   ' read all at once
' process in memory...
ws2.Range("A1").Resize(UBound(arr,1), UBound(arr,2)).Value = arr  ' write all at once
```

---

## 5. Chart objects

| Item | What / Why / When | Example |
|---|---|---|
| `ws.ChartObjects.Add(Left, Top, Width, Height)` | Create embedded chart. | `Set co = ws.ChartObjects.Add(100, 50, 500, 300)` |
| `co.Chart.ChartType` | `xlColumnClustered`, `xlBarClustered`, `xlLine`, `xlPie`, `xlXYScatter`, `xlArea`… | `co.Chart.ChartType = xlColumnClustered` |
| `Chart.SetSourceData Source` | Data range for chart. | `co.Chart.SetSourceData ws.Range("A1:B10")` |
| `Chart.SeriesCollection.Add / .NewSeries` | Add data series; `.Values`, `.XValues`, `.Name`. | `s.Values = ws.Range("B2:B10")` |
| `Chart.HasTitle / ChartTitle.Text` | Chart title. | `co.Chart.HasTitle = True` |
| `Chart.Axes(xlCategory/xlValue)` | Axes: `.HasTitle`, `.TickLabels.NumberFormat`, `.MinimumScale`. | — |
| `Chart.Legend / .DataLabels` | Legend position; data labels `ShowValue`. | — |
| `Chart.Export Filename` | Save chart as PNG/JPG. Why: email report image. | `co.Chart.Export strPath & ".png"` |
| `Chart.Location` | Move chart to own sheet / object. | — |
| `Series.Format.Fill.ForeColor.RGB` | Series colour. | `RGB(31,78,120)` |

Mistake: recording chart macro then hard-coding "Chart 1" name — name changes. Keep object variable.

---

## 6. PivotTable / PivotField

| Item | What / Why / When | Example |
|---|---|---|
| `wb.PivotCaches.Create(xlDatabase, SourceData)` | Create pivot cache from data. | `Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:F1000"))` |
| `pc.CreatePivotTable(TableDestination, TableName)` | Build pivot. | `Set pt = pc.CreatePivotTable(ws2.Range("A3"), "PivotExposure")` |
| `pt.PivotFields("State").Orientation` | Place field: `xlRowField`, `xlColumnField`, `xlPageField` (filter), `xlDataField`, `xlHidden`. `.Position` order. | `pt.PivotFields("State").Orientation = xlRowField` |
| `pt.AddDataField Field, Caption, Function` | Values: `xlSum`, `xlCount`, `xlAverage`, `xlMax`. | `pt.AddDataField pt.PivotFields("TIV"), "Sum of TIV", xlSum` |
| `PivotField.PivotItems("FL").Visible` | Show/hide item (filter). | Loop items, set Visible. |
| `pt.RefreshTable / pt.PivotCache.Refresh` | Refresh after data change. | — |
| `pt.RowGrand / ColumnGrand` | Grand totals on/off. | — |
| `pt.TableStyle2` | Pivot style name. | `"PivotStyleMedium9"` |
| `pt.DataBodyRange / RowRange` | Result ranges for copying. | — |

Mistake: source range fixed rows — new data rows missing. Use Excel Table as source.

---

## 7. ListObject (Excel Table)

| Item | What / Why / When | Example |
|---|---|---|
| `ws.ListObjects.Add(xlSrcRange, Range, , xlYes)` | Create table with headers. | `Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)` |
| `tbl.DataBodyRange` | Data rows only (no header/total). | `arr = tbl.DataBodyRange.Value2` |
| `tbl.HeaderRowRange / TotalsRowRange` | Header / total row. `tbl.ShowTotals = True`. | — |
| `tbl.ListColumns("TIV").DataBodyRange` | One column by name. Why: survives column moves. | — |
| `tbl.ListRows.Add` | Append row. | `tbl.ListRows.Add.Range.Value = arrRow` |
| `tbl.AutoFilter / tbl.Sort` | Table filter/sort. | — |
| `tbl.TableStyle` | Style name. | `"TableStyleMedium2"` |
| `tbl.Resize Range` | Change table size. | — |
| Structured reference in formula | `=SUM(ExposureTable[TIV])`, `[@TIV]` this row. | Auto-expands with data. |

---

## 8. Shape, Comment, Hyperlink, Validation, ConditionalFormatting, Name, Sort, Filter

**Shape:** `ws.Shapes.AddShape(msoShapeRectangle, L,T,W,H)`, `.TextFrame.Characters.Text`,
`.Fill.ForeColor.RGB`, `.OnAction = "MacroName"` (button!), `.Delete`.
Mistake: shapes float — print/position surprises.

**Comment (note):** `rng.AddComment "Check TIV"`, `rng.Comment.Text`, `rng.ClearComments`.
New threaded comments: `rng.AddCommentThreaded`.

**Hyperlink:** `ws.Hyperlinks.Add Anchor:=rng, Address:=url, TextToDisplay:="Open"`,
`rng.Hyperlink.Address`, `.Follow`.
Mistake: hyperlink formula `=HYPERLINK()` vs object — different things.

**Validation (data validation):**
```vba
With ws.Range("C2:C100").Validation
    .Delete
    .Add Type:=xlValidateList, Formula1:="FL,TX,LA,NY"
    .ErrorTitle = "Invalid state": .ErrorMessage = "Pick from list"
    .ShowError = True
End With
```
Types: `xlValidateList`, `xlValidateWholeNumber`, `xlValidateDecimal`, `xlValidateDate`,
`xlValidateCustom`. Mistake: paste bypasses validation — validate again in code.

**ConditionalFormatting:** `rng.FormatConditions.Add Type:=xlCellValue, Operator:=xlGreater, Formula1:="1000000"`,
then `.Interior.Color`. Also `xlExpression` (formula rule), color scales `AddColorScale`,
data bars `AddDatabar`, icon sets `AddIconSetCondition`. `.Delete` to clear.
Mistake: adding rules every run — duplicates pile up. Delete first.

**Name (defined name):** `wb.Names.Add "LastRow", "=Data!$A$100"`,
`Range("ExposureData")`, `Name.RefersToRange`, `Name.Delete`.
Why: formulas readable, ranges move safely. Mistake: sheet-scope vs workbook-scope duplicates.

**Sort object:**
```vba
With ws.Sort
    .SortFields.Clear
    .SortFields.Add Key:=ws.Range("B1:B100"), Order:=xlDescending
    .SetRange ws.Range("A1:F100")
    .Header = xlYes
    .Apply
End With
```

**Filter:** `ws.AutoFilter.Filters(Field).Criteria1`, `.On`, `ws.ShowAllData` (clear filters),
`ws.FilterMode`. Mistake: copying filtered range copies hidden rows too — use
`SpecialCells(xlCellTypeVisible)`.

---

## Interview one-liners

- "Select/Activate is recorded code; professional code works directly with objects."
- "Last row: `Cells(Rows.Count, col).End(xlUp).Row` — from bottom, gap-proof."
- "Value vs Text vs Formula: stored value, displayed text, formula string."
- "Speed: ScreenUpdating off, Calculation manual, arrays in memory, restore in cleanup."
- "UserInterfaceOnly protection lets macro write to protected sheet."
