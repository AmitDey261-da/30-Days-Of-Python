# Complete VBA Syntax & Functions Reference

Every keyword and built-in function, simple meaning. Runnable examples in
`01_Modules/13_All_Syntax_Keywords.bas` and `14_All_BuiltIn_Functions.bas`.

## Keywords / statements

| Keyword | Meaning |
|---|---|
| Dim | Declare variable |
| Const | Fixed constant value |
| ReDim / Preserve | Resize dynamic array / keep values |
| Static | Variable remembers value between calls |
| Public / Private / Friend | Scope: all modules / this module / same project |
| If Then ElseIf Else End If | Condition branching |
| Select Case | Many choices, cleaner than many If |
| For Next Step | Counted loop |
| For Each In | Loop collection/range/sheets |
| Do While/Until Loop | Loop while/until condition |
| While Wend | Old loop style |
| With End With | Avoid repeating object name |
| GoTo / GoSub Return | Jump to label / subroutine (avoid GoTo except error handler) |
| On Error Resume Next / GoTo label | Error handling |
| Resume / Resume Next | Continue after error |
| Exit Sub/Function/For/Do | Leave early |
| Call | Call procedure (optional) |
| Let / Set / Get | Value assign / object assign / property read |
| Property Get/Let/Set | Class/form properties |
| Type End Type | User-defined type |
| Enum | Named number list |
| Declare PtrSafe | Windows API declaration (64-bit safe) |
| Implements | Class implements interface |
| Event / RaiseEvent | Custom events in class/form |
| New | Create object instance |
| Nothing / Empty / Null | No object / never assigned / no valid data |
| Is | Compare objects |
| Like | Pattern match (* ? # [A-Z]) |
| Mod | Remainder |
| Not And Or Xor Eqv Imp | Logic operators |
| AddressOf | Function pointer for API callbacks |
| Attribute | Module metadata (VB_Name) |
| Option Explicit | Force variable declaration (always use) |
| Sub / Function | Procedure / procedure returning value |
| ByVal / ByRef | Pass copy / pass reference (default ByRef!) |
| Optional / ParamArray | Optional argument / many arguments |

## String functions
Len, Left, Right, Mid, InStr, InStrRev, Replace, Trim, LTrim, RTrim,
UCase, LCase, StrComp, StrConv, Split, Join, Format, Space, String,
Asc, Chr, AscW, ChrW, StrReverse.

## Math functions
Abs, Sgn, Int, Fix, Round (bankers rounding), Sqr, Exp, Log,
Sin, Cos, Tan, Atn, Rnd, Randomize.

## Conversion
CInt, CLng, CSng, CDbl, CCur, CStr, CBool, CDate, CVar, CVErr,
Val, Str, Hex, Oct.

## Date/time
Now, Date, Time, Timer, DateAdd, DateDiff, DatePart, DateSerial,
TimeSerial, DateValue, TimeValue, Year, Month, Day, Hour, Minute,
Second, Weekday, WeekdayName, MonthName.

## Array
Array, LBound, UBound, Split, Filter, IsArray, Join.

## Information / check
IsNumeric, IsDate, IsEmpty, IsNull, IsObject, IsArray, IsError,
VarType, TypeName, IsMissing.

## File
Dir, Kill, Name, MkDir, RmDir, ChDir, ChDrive, CurDir, FileLen,
FileDateTime, FreeFile, Open, Close, Print #, Write #, Input #,
Line Input #, EOF, LOF, Seek, Get, Put, Loc.

## Interaction / system
MsgBox, InputBox, Beep, Shell, Environ, SendKeys, AppActivate,
DoEvents, SendKeys (avoid).

## Financial (banking)
PV, FV, PMT, Rate, NPer, IPmt, PPmt, NPV (WorksheetFunction),
IRR, MIRR, SLN, SYD, DDB.

## Error / object
Err (Number, Description, Clear, Raise), Error, CVErr,
CreateObject, GetObject, CallByName, TypeName.

## Excel object model (exhaustive core)
Application (ScreenUpdating, Calculation, EnableEvents, DisplayAlerts,
StatusBar, OnTime, GetOpenFilename, FileDialog, WorksheetFunction,
Evaluate, Union, Intersect), Workbook (Worksheets, Names, PivotCaches,
Save, SaveAs, Close, RefreshAll), Worksheet (Range, Cells, Rows,
Columns, UsedRange, PivotTables, ChartObjects, ListObjects, AutoFilter,
PageSetup, Protect), Range (Value, Formula, Offset, Resize, End,
CurrentRegion, SpecialCells, Find, Replace, Sort, RemoveDuplicates,
Copy, PasteSpecial, NumberFormat, Font, Interior, Borders, Validation,
FormatConditions, Hyperlinks, Comment), Chart/ChartObject/Series,
PivotTable/PivotField/PivotCache, ListObject (Excel Table),
Name (named range), Shape, Sort object, AutoFilter/AdvancedFilter.

## WorksheetFunction majors
Sum, Average, Count, CountIf, CountIfs, SumIf, SumIfs, AverageIfs,
VLookup, HLookup, XLookup, Index, Match, IfError, Max, Min, Median,
StDev_S, Percentile_Inc, Rank, RoundUp, RoundDown, Proper, Trim,
NPV, IRR, PMT via Evaluate, Transpose, Unique/Sort/Filter (365).

## Data types
Boolean, Byte, Integer, Long, LongLong, Single, Double, Currency,
Decimal, Date, String, Variant, Object, user Type, Enum.
Rule: whole numbers → Long, decimals → Double, money → Currency.
