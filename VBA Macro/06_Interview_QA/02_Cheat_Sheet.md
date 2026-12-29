# VBA Cheat Sheet

## Shortcuts
Alt+F11 VBA editor · Alt+F8 macros · F5 run · F8 step · F9 breakpoint ·
Ctrl+G Immediate Window · F4 Properties · Ctrl+Space IntelliSense ·
Ctrl+Break stop macro · Alt+F11 back to Excel.

## Hierarchy
Application > Workbook > Worksheet > Range > Cell.
UserForm > Controls. PivotCache > PivotTable > PivotField.
ChartObject > Chart > SeriesCollection > Series.

## Golden code snippets

Last row: `lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row`

Fast array:
```vba
arr = ws.Range("A2:F" & lngLast).Value
' process arr(r,c) in memory
ws.Range("A2").Resize(UBound(arr,1), UBound(arr,2)).Value = arr
```

Dictionary group sum:
```vba
dict(key) = dict(key) + value
```

Error pattern:
```vba
On Error GoTo ErrHandler
Application.ScreenUpdating = False
' work
CleanExit:
Application.ScreenUpdating = True
Exit Sub
ErrHandler:
MsgBox Err.Number & ": " & Err.Description, vbCritical
Resume CleanExit
```

Select file:
```vba
strPath = Application.GetOpenFilename("CSV (*.csv),*.csv")
If strPath = False Then Exit Sub
```

SQL to sheet:
```vba
rs.Open strSql, conn, 3, 1
ws.Range("A2").CopyFromRecordset rs
```

HTTP GET:
```vba
http.Open "GET", strUrl, False
http.setRequestHeader "User-Agent", "Mozilla/5.0"
http.Send
If http.Status = 200 Then strHtml = http.responseText
```

## Naming
ws worksheet, wb workbook, rng range, lng Long, dbl Double, str String,
bln Boolean, dt Date, arr array, dict Dictionary, cmd button, txt textbox,
cbo combobox, lst listbox, frm form.

## Common errors
9 subscript/sheet missing · 13 type mismatch · 91 object not set (forgot Set) ·
1004 range/protected · 424 object required · 438 wrong property/method.

## Professional checklist
Option Explicit · Long for rows · validate input · error handler + cleanup ·
arrays not cell loops · no Select · Dictionary lookup · parameters in SQL ·
no passwords in code · comment why · test edge cases · save .xlsm.
