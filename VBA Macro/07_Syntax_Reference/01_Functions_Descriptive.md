# VBA Built-In Functions — What, Why, When, Example

For **Amit Dey**. Every important VBA function in simple English.
Format: **Function** — what it does. Why/when you use it. Example with result.

> Remember: a function *returns a value*. `x = Len("Florida")` puts 7 in x.
> Functions can be nested: `UCase(Trim(strState))` = trim first, then upper case.

---

## 1. String (text) functions — data cleaning daily work

| Function | What / Why / When | Example → Result |
|---|---|---|
| `Len(text)` | Length in characters. Check empty, validate codes. | `Len("Florida")` → 7 |
| `Left(text, n)` | First n characters. State codes, prefixes. | `Left("Florida", 2)` → "Fl" |
| `Right(text, n)` | Last n characters. Year from policy id. | `Right("POL-2026", 4)` → "2026" |
| `Mid(text, start, n)` | Middle part from position start. Extract codes. | `Mid("POL-FL-001", 5, 2)` → "FL" |
| `InStr(start, text, find)` | Position of substring, 0 if not found. Search/validate. | `InStr(1, "Florida", "rid")` → 4 |
| `InStrRev(text, find)` | Search from the right. Last backslash in path. | `InStrRev("C:\a\b.txt", "\")` → 5 |
| `Replace(text, find, repl)` | Replace all occurrences. Clean commas, fix names. | `Replace("1,250,000", ",", "")` → "1250000" |
| `Trim / LTrim / RTrim` | Remove spaces (both/left/right). Client data cleaning. | `Trim("  FL  ")` → "FL" |
| `UCase / LCase` | UPPER / lower case. Safe matching. | `UCase("Florida")` → "FLORIDA" |
| `StrComp(a, b, compare)` | Compare text: 0 equal, -1/1 order. `vbTextCompare` ignores case. | `StrComp("FL","fl",vbTextCompare)` → 0 |
| `Split(text, delimiter)` | Text → array. CSV line, name parts. | `Split("FL,TX,CA", ",")` → array 0..2 |
| `Join(array, delimiter)` | Array → text. Build lists/SQL IN clause. | `Join(arr, ",")` → "FL,TX,CA" |
| `Format(value, pattern)` | Format number/date as text. Reports, file names. | `Format(1250000, "#,##0")` → "1,250,000" |
| `FormatCurrency / FormatNumber / FormatPercent / FormatDateTime` | Ready-made formats. | `FormatPercent(0.8)` → "80.00%" |
| `Space(n)` / `String(n, char)` | Repeat space/character. Padding, separator lines. | `String(10, "-")` → "----------" |
| `Asc(char)` / `Chr(code)` | Character ↔ ASCII code. `Chr(10)` line break in MsgBox, `Chr(34)` quote. | `Chr(65)` → "A" |
| `AscW / ChrW` | Unicode versions. | `ChrW(8377)` → ₹ |
| `StrConv(text, vbProperCase)` | Title Case / upper / lower / unicode conversions. | `StrConv("florida", vbProperCase)` → "Florida" |
| `StrReverse(text)` | Reverse text. Rare; palindrome checks. | `StrReverse("abc")` → "cba" |

**CAT example:** clean client state field:
```vba
strState = UCase(Trim(CStr(ws.Cells(lngRow, 3).Value)))  ' " florida " -> "FLORIDA"
If InStr(1, strState, "FLORIDA") > 0 Then dblFactor = 1.5
```

## 2. Math functions

| Function | What / Why / When | Example → Result |
|---|---|---|
| `Abs(n)` | Absolute value, remove minus. Difference magnitude. | `Abs(-500)` → 500 |
| `Sgn(n)` | Sign: -1, 0, 1. Direction checks. | `Sgn(-5)` → -1 |
| `Int(n)` | Round down to whole (floor). | `Int(7.9)` → 7; `Int(-7.1)` → -8 |
| `Fix(n)` | Cut decimal part (truncate). | `Fix(-7.9)` → -7 |
| `Round(n, decimals)` | Banker's rounding (half to even!). Reports. | `Round(2.5, 0)` → 2 ⚠ |
| `Sqr(n)` | Square root. Volatility, distance. | `Sqr(144)` → 12 |
| `Exp(n)` / `Log(n)` | e^n / natural log. Growth, lognormal severity. | `Log(Exp(1))` → 1 |
| `Sin Cos Tan Atn` | Trigonometry, radians. Geospatial distance. | `Sin(0)` → 0 |
| `Rnd` / `Randomize` | Random 0–<1; seed first. Simulation. | `Int(Rnd*6)+1` → dice 1–6 |

⚠ **Interview trap:** VBA `Round` uses banker's rounding: `Round(2.5)=2`, `Round(3.5)=4`.
Excel worksheet `ROUND(2.5,0)=3`. For financial half-up use
`Application.WorksheetFunction.Round(value, 2)` or your own function.

## 3. Conversion functions — change data type safely

| Function | Converts to | Example / Note |
|---|---|---|
| `CInt / CLng` | Integer / Long | `CLng("15234")` → 15234 |
| `CSng / CDbl` | Single / Double | `CDbl("1250.75")` → 1250.75 |
| `CCur` | Currency (exact money) | `CCur("999.99")` |
| `CStr` | String | `CStr(2026)` → "2026" |
| `CBool` | Boolean | `CBool(1)` → True; `CBool(0)` → False |
| `CDate` | Date | `CDate("30-Dec-2026")` |
| `CVar` | Variant | Rare |
| `CByte` | Byte 0–255 | Small codes |
| `Val(text)` | Number from text start; ignores trailing junk | `Val("1250abc")` → 1250; `Val("abc")` → 0 |
| `Str(number)` | Number → text with leading space for sign | `Str(5)` → " 5" (prefer CStr) |
| `Hex(n)` / `Oct(n)` | Hexadecimal / octal text | `Hex(255)` → "FF" (colours) |
| `CVErr(xlErrNA)` | Error value for cell | Return #N/A from UDF |

**Why:** Cell values arrive as Variant. Convert explicitly: `dblTIV = CDbl(ws.Cells(r, 5).Value)`.
Guard first with `IsNumeric` to avoid Type mismatch (error 13).

## 4. Date and time functions — reporting periods

| Function | What | Example |
|---|---|---|
| `Now` | Current date + time | `Now` → 30-12-2026 13:05:22 |
| `Date` / `Time` | Today / current time only | `Date` → 30-12-2026 |
| `DateAdd("m", 3, dt)` | Add interval: yyyy q m d ww w h n s | +3 months |
| `DateDiff("d", dt1, dt2)` | Difference in interval | Days between |
| `DatePart("yyyy", dt)` | Extract part | Year number |
| `Year / Month / Day(dt)` | Extract parts directly | `Month(Date)` → 12 |
| `Hour / Minute / Second(tm)` | Time parts | |
| `DateSerial(y, m, d)` | Build date safely | `DateSerial(2026,12,31)` |
| `TimeSerial(h, m, s)` | Build time | `TimeSerial(9,30,0)` |
| `Weekday(dt)` | 1=Sunday … 7=Saturday | Weekend check |
| `WeekdayName(n)` / `MonthName(n)` | Names | `MonthName(12)` → "December" |
| `DateValue(text)` / `TimeValue(text)` | Parse text | `DateValue("31-Dec-2026")` |
| `Timer` | Seconds since midnight | Performance timing |
| `Format(dt, "yyyy-mm-dd")` | Date as text for file names | "2026-12-30" |

**Example — quarter-end report date:**
```vba
Dim dtReport As Date
dtReport = DateSerial(Year(Date), Month(Date) + 1, 0)  ' last day of this month
```

## 5. Array functions

| Function | What / Why | Example |
|---|---|---|
| `Array(a, b, c)` | Create Variant array quickly | `Array("FL","TX","CA")` |
| `LBound(arr)` / `UBound(arr)` | First / last index. Loop safely. | `For i = LBound(a) To UBound(a)` |
| `Split` / `Join` | Text ↔ array (Section 1) | |
| `Filter(arr, match)` | Sub-array containing text | Find states with "FL" |
| `IsArray(x)` | Check array | Before UBound |
| `Erase arr` | Free/reset array (statement) | After big processing |

⚠ `UBound` on an uninitialised dynamic array → error 9. Check with a flag or
`On Error Resume Next` + `Err.Number` pattern, or track count yourself.

## 6. Information / checking functions — defensive coding

| Function | True when | Use |
|---|---|---|
| `IsNumeric(x)` | Can convert to number | Before CDbl on client data |
| `IsDate(x)` | Can convert to date | Before CDate |
| `IsEmpty(x)` | Variant never assigned | Blank cell check |
| `IsNull(x)` | Database Null | SQL Recordset fields |
| `IsObject(x)` | Object reference | Generic code |
| `IsArray(x)` | Array | Before looping |
| `IsError(x)` | Error value (#N/A etc.) | After VLookup |
| `IsMissing(arg)` | Optional argument omitted | Optional Variant params |
| `VarType(x)` | Numeric type code | Debugging Variant |
| `TypeName(x)` | Type as text "Double", "String" | Debugging/logging |
| `IIf(cond, trueVal, falseVal)` | Inline If | Short choice ⚠ evaluates BOTH sides |
| `Choose(index, a, b, c)` | Pick by position 1..n | Month/quarter names |
| `Switch(cond1, val1, cond2, val2)` | First true condition's value | Grade bands |
| `Partition(n, start, stop, interval)` | Range label text | Age bands |

⚠ `IIf` trap: `IIf(dblPremium=0, 0, dblLosses/dblPremium)` still divides by zero
because both branches evaluate. Use full `If` block for dangerous branches.

## 7. File functions

| Function | What | Example |
|---|---|---|
| `Dir(path)` | First matching file name, "" if none; call `Dir` again for next | File exists check |
| `FreeFile` | Next free file number | Before Open |
| `EOF(n)` | End of opened file reached | Read loop condition |
| `LOF(n)` | Length of opened file | Progress % |
| `FileLen(path)` | File size bytes | Validate download |
| `FileDateTime(path)` | Modified date/time | Freshness check |
| `GetAttr(path)` | Attributes (vbDirectory etc.) | Folder check |
| `CurDir` | Current folder | Debugging paths |
| `Environ("USERNAME")` | Environment variable | User name, temp path |

```vba
If Len(Dir(strPath)) = 0 Then
    MsgBox "File not found: " & strPath, vbExclamation
    Exit Sub
End If
```

## 8. Interaction functions

| Function | What | Example |
|---|---|---|
| `MsgBox(prompt, buttons, title)` | Message + choice | `If MsgBox("Continue?", vbYesNo) = vbYes Then` |
| `InputBox(prompt, title, default)` | Ask text input | State filter |
| `Application.InputBox(...)` | Excel version, can pick Range (Type:=8) | Let user select data |
| `Application.GetOpenFilename` | File picker dialog | Sample project |
| `Application.FileDialog(msoFileDialogFolderPicker)` | Folder picker | Output folder |

## 9. Financial functions — banking interview gold

| Function | Meaning | Example |
|---|---|---|
| `Pmt(rate, nper, pv)` | EMI / loan payment per period | `Pmt(0.01, 12, -100000)` monthly EMI |
| `PV(rate, nper, pmt)` | Present value | Value today of future payments |
| `FV(rate, nper, pmt)` | Future value | Savings growth |
| `Rate(nper, pmt, pv)` | Interest rate per period | Loan rate from EMI |
| `NPer(rate, pmt, pv)` | Number of periods | Months to repay |
| `IPmt / PPmt` | Interest / principal part of a payment | Amortisation schedule |
| `NPV(rate, values())` | Net present value | Project appraisal |
| `IRR(values())` | Internal rate of return | Project return % |
| `SLN / SYD / DDB` | Depreciation methods | Asset accounting |

Sign rule: money out = negative, money in = positive. EMI example:
```vba
' Loan 5,00,000, 9% yearly, 5 years -> monthly EMI
dblEMI = -Pmt(0.09 / 12, 5 * 12, 500000)   ' positive EMI amount
```

## 10. Object functions

| Function | What | Example |
|---|---|---|
| `CreateObject("Scripting.Dictionary")` | Late-bound object creation | Dictionary, FSO, ADODB, XMLHTTP |
| `GetObject(path)` | Existing object / file's object | Open workbook invisibly |
| `CallByName(obj, "Method", vbMethod)` | Call method by text name | Dynamic dispatch (advanced) |
| `RGB(r, g, b)` | Colour number | `RGB(31,78,120)` navy header |
| `QBColor(n)` | Old 16 colours | Legacy |

## 11. WorksheetFunction — Excel formulas inside VBA

`Application.WorksheetFunction.Sum(rng)`, `.VLookup`, `.Index`, `.Match`,
`.SumIfs`, `.CountIfs`, `.Average`, `.Max`, `.Min`, `.Round` (half-up!).

- **Why:** Reuse Excel's engine instead of writing loops.
- **When:** Totals, lookups on sheet data.
- **Trap:** WorksheetFunction raises runtime error when formula would return
  #N/A. `Application.VLookup` (without WorksheetFunction) returns error value
  you can test with `IsError`. Know both forms — interview favourite.
- `Evaluate("SUM(A1:A10)")` / `[SUM(A1:A10)]` evaluates formula text.

## 12. Error and misc functions

| Function | What |
|---|---|
| `Error(number)` | Error message text for a code |
| `CVErr(...)` | Error Variant for cells |
| `DoEvents` | Let Excel breathe during long loop (update progress bar); use sparingly, allows re-entry clicks |
| `MacID` | Legacy Mac, ignore |

---

## Function selection cheat line

Cleaning text → Trim/UCase/Replace/Split. Numbers → Abs/Round/Int.
Checking → IsNumeric/IsEmpty/IsError. Dates → DateAdd/DateDiff/Format.
Money → Pmt/PV/FV/NPV/IRR. Files → Dir/FreeFile/EOF.
User → MsgBox/InputBox/GetOpenFilename. Excel engine → WorksheetFunction.
