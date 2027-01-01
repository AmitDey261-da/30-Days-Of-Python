# Macro VBA — Questions and Answers

Excel automation for reporting and DQ.

## Concepts — what / why / when

### Sub / Function
- **What:** Sub does action; Function returns value.
- **Why:** Automate report steps; custom calculation.
- **When:** Daily Excel reporting.
- **Example:** Sub RefreshReport() ... End Sub.

### Range / Cells
- **What:** Reference sheet cells in code.
- **Why:** Read/write holdings table.
- **When:** Formatting, checks.
- **Example:** ws.Cells(r, 1).Value.

### Loop + If
- **What:** Repeat rows, act on condition.
- **Why:** Flag missing price/negative value.
- **When:** DQ macro.
- **Example:** For r = 2 To lastRow ... If ... Then highlight.

### Error handling
- **What:** On Error GoTo handler with clear message.
- **Why:** Macro fails safely, not half-updated file.
- **When:** Production macros.
- **Example:** Log error, restore settings.

### ADODB SQL from Excel
- **What:** Query SQL Server from VBA.
- **Why:** Pull holdings directly, no manual copy.
- **When:** Reporting automation.
- **Example:** Connection + Recordset, parameterised query.


## Interview questions with proper answers

**Q1. Why macro for risk reporting?**

A: Same steps daily: refresh data, format, check breaks, save dated copy. Macro reduces manual error and time; logic must be documented and tested.

**Q2. Sub vs Function?**

A: Sub performs action, no return. Function returns a value usable in cell formula.

**Q3. How find last row?**

A: ws.Cells(ws.Rows.Count, 1).End(xlUp).Row — robust vs hard-coded row number.

**Q4. Option Explicit why?**

A: Forces Dim declarations, catches typo variable names at compile time.

**Q5. How highlight breaks?**

A: Loop rows, If price blank or value negative Then fill cell red and count breaks, show MsgBox summary.

**Q6. Late vs early binding?**

A: Early needs reference set, IntelliSense, version risk. Late CreateObject works across versions, no reference. Prefer late for shared files.

**Q7. How avoid slow macro?**

A: ScreenUpdating/Calculation off during run, work with arrays not cell-by-cell where possible, restore settings in error handler.

**Q8. UserForm use?**

A: Input form for report date/portfolio with validation before running macro. Prevent wrong date selection.

**Q9. How connect SQL Server?**

A: ADODB connection with trusted connection, parameterised command to avoid SQL injection, copy Recordset to sheet, close objects.

**Q10. Macro security?**

A: Enable only trusted macros, sign code where possible, never run unknown .xlsm from email. Keep macro file separate from data where possible.

**Q11. Debug.Print / breakpoints?**

A: Print values to Immediate Window, F9 breakpoint, F8 step through. Test on copy with known breaks.

**Q12. What VBA level honestly?**

A: Working automation for Excel reporting and DQ checks; code in this folder is syntax-checked by inspection, test in Excel before production use.


## Common mistakes

- Running macro on only copy of file.
- No error handler leaving calculation off.
- Hard-coded dates/paths.
- Enabling unknown macros.

## Practice (answers in the Q&A above — cover and recall)

1. Why macro for risk reporting?
2. Sub vs Function?
3. How find last row?
4. Option Explicit why?
5. How highlight breaks?
