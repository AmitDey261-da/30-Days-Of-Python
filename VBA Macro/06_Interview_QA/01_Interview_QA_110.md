# VBA Interview Q&A — Basic to Very Complex (110 Questions)

Simple answers. Speak: what, why, example.

**1. What is VBA?**
Visual Basic for Applications, automation language inside Excel/Office. Record or write macros to automate repetitive work.

**2. What is a macro?**
Saved VBA procedure (Sub) that performs actions in Excel.

**3. How open VBA editor?**
Alt+F11. Run macro Alt+F8 or F5 in editor.

**4. Difference .xlsx vs .xlsm?**
xlsx cannot store macros; xlsm macro-enabled. Save As xlsm or macros deleted.

**5. What is Option Explicit?**
Forces declare all variables with Dim. Catches typos. Always use.

**6. Sub vs Function?**
Sub performs action, no return. Function returns value, usable in formulas.

**7. Dim meaning?**
Declare variable and type, e.g. Dim lngRow As Long.

**8. Integer vs Long?**
Integer -32768..32767 small; Long big. Rows exceed Integer, always Long for rows.

**9. Double vs Currency?**
Double decimal floating; Currency exact money 4 decimals.

**10. Variant?**
Holds any type, flexible but slower/memory. Use for arrays from ranges, unknown data.

**11. Const?**
Fixed value cannot change, e.g. Public Const TAX_RATE=0.18.

**12. Public vs Private?**
Public visible all modules; Private only same module.

**13. Static variable?**
Keeps value between procedure calls.

**14. ByVal vs ByRef?**
ByVal copy, original safe. ByRef reference, changes original. Default ByRef, so write ByVal explicitly.

**15. Optional argument?**
Optional param with default, check IsMissing for Variant.

**16. ParamArray?**
Accept any number arguments as array.

**17. MsgBox vs InputBox?**
MsgBox shows message/buttons; InputBox asks user text. Application.InputBox can force number/range.

**18. Range vs Cells?**
Range A1 notation; Cells(row,col) numeric, best in loops.

**19. Offset and Resize?**
Offset move from range; Resize change size. Together build dynamic ranges.

**20. UsedRange vs CurrentRegion?**
UsedRange all used incl formatting; CurrentRegion table block around cell.

**21. Last row code?**
Cells(Rows.Count,1).End(xlUp).Row - professional standard.

**22. Last column?**
Cells(1,Columns.Count).End(xlToLeft).Column.

**23. Union Intersect?**
Union combine ranges; Intersect overlap, check Nothing.

**24. SpecialCells?**
Blanks, formulas, constants, visible cells after filter.

**25. Copy values fast?**
Range.Value = Range.Value avoids clipboard.

**26. Find method?**
Cells.Find What, LookIn, LookAt; check Nothing if not found.

**27. If vs Select Case?**
If few conditions; Select Case many values/ranges cleaner.

**28. For vs For Each?**
For counted/index; For Each collection/range/sheets.

**29. Do While vs Do Until?**
While runs while True; Until runs until True. Check position pre/post test.

**30. Exit For/Sub?**
Leave loop/procedure early.

**31. Array types?**
Fixed, dynamic ReDim Preserve, Variant Array(), 2D from range.

**32. LBound UBound?**
First/last index of array.

**33. ReDim Preserve limit?**
Only last dimension can resize preserving data.

**34. Split Join?**
Split text to array by delimiter; Join array to text.

**35. Dictionary?**
Key-value lookup Scripting.Dictionary, Exists, Keys, Count. Group-by, dedupe, lookup.

**36. Collection vs Dictionary?**
Collection ordered items optional key; Dictionary key-value, Exists check, faster lookup.

**37. String functions main?**
Len Left Right Mid InStr Replace Trim UCase LCase Format Split Join.

**38. Trim vs WorksheetFunction.Trim?**
VBA Trim outer spaces; Excel Trim also inner extra spaces.

**39. InStr return?**
Position found, 0 if not found.

**40. Format function?**
Format(value, pattern) numbers/dates/percent text.

**41. Date functions?**
Date Now DateAdd DateDiff DateSerial Year Month Day Weekday.

**42. DateAdd intervals?**
d day, m month, yyyy year, h hour, n minute, s second.

**43. Workbook vs ThisWorkbook vs ActiveWorkbook?**
ThisWorkbook contains macro; ActiveWorkbook on screen. Professional use ThisWorkbook.

**44. Worksheet get or create?**
On Error Resume Next set sheet, if Nothing add and name.

**45. Open workbook code?**
Workbooks.Open path; Save; Close SaveChanges False.

**46. FileDialog/GetOpenFilename?**
User select file/folder; check False cancel.

**47. FileSystemObject?**
Scripting FSO files/folders exists, create, list, copy.

**48. Dir Kill Name MkDir?**
Dir list/find, Kill delete file, Name rename, MkDir create folder.

**49. Read text file?**
Open For Input, Line Input loop EOF, Close. FreeFile number.

**50. Formatting code?**
Font Interior Borders Alignment NumberFormat AutoFit.

**51. Conditional formatting VBA?**
FormatConditions.Add cell value/expression/color scale/data bar.

**52. Data validation VBA?**
Range.Validation.Add list/whole/date with error/input messages.

**53. Freeze panes filter?**
FreezePanes True at A2; AutoFilter on CurrentRegion.

**54. Write formula VBA?**
Range.Formula = '=B2*C2'; FormulaR1C1 alternative.

**55. Named range?**
Workbook.Names.Add name RefersTo range.

**56. PivotTable VBA steps?**
PivotCaches.Create, CreatePivotTable, set Row/Column/Data fields, style, refresh.

**57. Refresh pivot?**
PivotTable.RefreshTable; Workbook.RefreshAll connections.

**58. Chart VBA?**
ChartObjects.Add, ChartType, SetSourceData, title, axes, series format, data labels.

**59. Sort VBA?**
Range.Sort Key1 Order1 Header xlYes, multiple keys.

**60. AutoFilter VBA?**
CurrentRegion.AutoFilter Field Criteria; visible copy SpecialCells.

**61. RemoveDuplicates?**
Range.RemoveDuplicates Columns array Header.

**62. Summary stats VBA?**
WorksheetFunction Sum Average Median StDev Percentile CountIf SumIfs.

**63. Clean data VBA?**
Array loop Trim UCase, blanks, negatives, duplicates, write back once.

**64. Reconciliation VBA?**
Dictionary previous by ID, compare current, change percent flag >10%.

**65. DQ checks VBA?**
Count blanks negatives duplicates missing mandatory, report.

**66. Error handling pattern?**
On Error GoTo handler, cleanup restore settings, MsgBox/log, Resume cleanup.

**67. On Error Resume Next danger?**
Ignores errors; check Err.Number, turn off GoTo 0, never blanket use.

**68. Err object?**
Err.Number Description Clear Raise custom vbObjectError+1000.

**69. Debug tools?**
F8 step, F9 breakpoint, Ctrl+G Immediate Debug.Print, Locals, Watch, Assert.

**70. Common errors 9 13 91 1004?**
9 subscript/sheet,13 type mismatch,91 object not set,1004 range/protected.

**71. ScreenUpdating Calculation EnableEvents?**
Turn off for speed, always restore in cleanup even on error.

**72. Array speed secret?**
Read range to Variant array, process memory, write once. Avoid cell loop/select.

**73. Avoid Select Activate why?**
Slow, fragile, screen dependent. Work directly with objects.

**74. Early vs late binding?**
Early reference IntelliSense faster version risk; late CreateObject portable no IntelliSense.

**75. Class module?**
Blueprint object with properties/methods/events; instantiate New.

**76. Property Get Let Set?**
Get read, Let value write, Set object write. Encapsulation validation.

**77. Type vs Class?**
Type simple data bundle; Class data+behaviour+events.

**78. Enum?**
Named constants list, readable code.

**79. Events Workbook Worksheet?**
Workbook_Open BeforeSave; Worksheet_Change SelectionChange in sheet/ThisWorkbook module.

**80. EnableEvents in Change event?**
Turn off before writing cells to avoid infinite loop, restore after.

**81. UserForm create steps?**
Insert UserForm, controls toolbox, name properties F4, double-click paste code, Show.

**82. UserForm Initialize vs Activate?**
Initialize created fill controls; Activate shown/focus.

**83. Modal vs modeless?**
Show modal must finish; vbModeless can click sheet.

**84. Hide vs Unload?**
Hide keep values memory; Unload destroy values lost.

**85. Validation UserForm?**
Check empty IsNumeric selection, MsgBox SetFocus Exit Sub.

**86. ListBox multi select?**
MultiSelect property, loop Selected(i).

**87. ComboBox fill?**
List = Array or range Value; Value selected.

**88. Dynamic controls?**
Controls.Add Forms.TextBox.1 name, set position; expert runtime UI.

**89. Progress bar?**
Label width grow + Repaint DoEvents, or Application.StatusBar.

**90. Web scraping VBA tools?**
MSXML2.XMLHTTP/WinHttp GET POST, HTMLFile parse tags/class/id/table.

**91. Scraping ethics?**
Terms robots.txt permission, gentle rate, no captcha/login bypass, prefer API.

**92. JSON in VBA?**
No built-in; manual extract simple, VBA-JSON library serious.

**93. RegEx VBA?**
VBScript.RegExp pattern Global Execute Replace, validate extract.

**94. XML VBA?**
MSXML2.DOMDocument LoadXML SelectSingleNode XPath.

**95. SQL Server VBA?**
ADODB Connection Recordset Command, connection string, CopyFromRecordset.

**96. Connection string Windows auth?**
Provider SQLOLEDB Data Source server Initial Catalog db Integrated Security SSPI.

**97. Parameter query why?**
Prevent SQL injection, type safety, ? placeholders CreateParameter.

**98. Stored procedure VBA?**
CommandType adCmdStoredProc, parameters, Execute.

**99. Transaction VBA?**
BeginTrans CommitTrans RollbackTrans on error, all or nothing.

**100. CopyFromRecordset?**
Write all SQL rows to sheet one line fast, headers Fields Name.

**101. Outlook email VBA?**
CreateObject Outlook.Application CreateItem To Subject Body Attachments Display/Send.

**102. API Declare PtrSafe?**
Windows API; PtrSafe required 64-bit Excel VBA7 conditional compile.

**103. Recursion?**
Function calls itself with stop condition, factorial/tree.

**104. AddressOf?**
Function pointer for API callbacks timers.

**105. Implements interface?**
Class implements interface class contract methods.

**106. Event RaiseEvent?**
Class/form declares Event, RaiseEvent fires, WithEvents listens.

**107. Like operator?**
Pattern * ? # [A-Z] matching.

**108. Is Nothing Empty Null?**
Nothing no object; Empty unassigned; Null invalid/no data database.

**109. Mod operator?**
Remainder, even/odd banded rows.

**110. Financial functions?**
PMT PV FV Rate NPer IPmt PPmt NPV IRR banking.

**111. PMT EMI formula?**
-Pmt(rate/12, months, principal).

**112. XLookup VLookup Index Match?**
XLookup modern; Index+Match flexible left lookup; VLookup classic.

**113. Evaluate?**
Evaluate formula string, SUM range, dynamic.

**114. ListObject Table?**
Excel Table structured refs, ListRows, auto expand filter style.

**115. Protect sheet VBA?**
Worksheet.Protect password UserInterfaceOnly True allows macro edit.

**116. Application.OnTime?**
Schedule macro future time, cancel with Schedule False.

**117. SendKeys why avoid?**
Unreliable focus timing; use object model/API.

**118. Shell Environ?**
Shell run program; Environ username computername path variables.

**119. CallByName?**
Call method/property by string name dynamic.

**120. GetObject CreateObject?**
GetObject running/file object; CreateObject new COM instance.

**121. Performance expert checklist?**
Arrays, no Select, ScreenUpdating off, calculation manual, Dictionary lookup, avoid clipboard, early exit.

**122. Interview complex automation design?**
Input validation, process array/dictionary, output summary chart, error log, cleanup, documentation, test cases.

