# VBA Operators and Data Types — What, Why, When, Example

For **Amit Dey**. Simple English, deep detail.

---

## 1. Arithmetic operators

| Operator | Meaning | Example → Result |
|---|---|---|
| `+` | Add | `5 + 3` → 8 |
| `-` | Subtract / negative | `5 - 3` → 2; `-x` flips sign |
| `*` | Multiply | `5 * 3` → 15 |
| `/` | Divide (decimal result) | `7 / 2` → 3.5 |
| `\` | Integer division (whole part) | `7 \ 2` → 3 |
| `Mod` | Remainder after division | `7 Mod 2` → 1. Even check: `n Mod 2 = 0` |
| `^` | Power | `2 ^ 10` → 1024. Square: `x ^ 2` |

**When:** `\` and `Mod` for paging, grouping, every-nth-row, odd/even banding:
```vba
If lngRow Mod 2 = 0 Then rng.Interior.Color = RGB(217, 226, 243)  ' banded rows
```

## 2. Concatenation operator `&`

- **What:** Joins text. Converts numbers/dates to text automatically.
- **Why not `+`:** `"5" + 3` → 8 (VBA adds numbers); `"5" & 3` → "53" (joins).
  Always use `&` for text building — interview point.
- **Example:** `strMsg = "State " & strState & " TIV " & Format(dblTIV, "#,##0")`

## 3. Comparison operators

| Operator | Meaning |
|---|---|
| `=` | Equal (also assignment — context decides) |
| `<>` | Not equal |
| `<` `>` `<=` `>=` | Less / greater / or equal |
| `Is` | Same object reference: `If ws Is Nothing Then` |
| `Like` | Pattern match: `*` any chars, `?` one char, `#` one digit, `[A-Z]` range |
| `In` | Only in `For Each x In collection` and `Select Case` lists — VBA has no Python-style `in` test; use Dictionary.Exists or InStr |

```vba
If strPolicyId Like "POL-####" Then   ' POL- plus exactly 4 digits
If strState Like "FL*" Then           ' starts with FL
If Not rng Is Nothing Then            ' object exists
```

## 4. Logical operators

| Operator | Meaning | Example |
|---|---|---|
| `And` | Both True | `dblTIV > 0 And strState = "FL"` |
| `Or` | At least one True | `strState = "FL" Or strState = "TX"` |
| `Not` | Reverse | `Not IsEmpty(x)` |
| `Xor` | Exactly one True | Rare |
| `Eqv` | Both same | Rare |
| `Imp` | Implication | Very rare, legacy |

⚠ **No short-circuit in VBA:** `And`/`Or` evaluate both sides always.
`If dblPremium <> 0 And dblLosses / dblPremium > 1 Then` still divides by zero.
Nest the Ifs or compute safely first. Interview favourite!

## 5. Operator precedence (order of calculation)

Highest to lowest:
1. `^` power
2. `-` negative sign
3. `*` `/`
4. `\` integer division
5. `Mod`
6. `+` `-`
7. `&` concatenation
8. Comparison `= <> < > <= >= Is Like`
9. `Not`
10. `And`
11. `Or`
12. `Xor`, `Eqv`, `Imp`

**Rule:** Do not memorise — use parentheses. `(a + b) * c` is clear to everyone.
Parentheses are free; confusion is expensive.

## 6. Data types — choose the right box

| Type | Stores | Range / Size | Use when |
|---|---|---|---|
| `Boolean` | True/False | 2 bytes | Flags: blnFound |
| `Byte` | Whole 0–255 | 1 byte | Tiny codes, binary data |
| `Integer` | Whole | -32,768 to 32,767 | ⚠ Almost never — overflow risk |
| `Long` | Whole | ±2.1 billion | **Default whole number**: rows, counts, IDs |
| `LongLong` | Whole | ±9.2 quintillion (64-bit Excel) | Huge counts, API |
| `Single` | Decimal | ~7 digits precision | Rare; Double is safer |
| `Double` | Decimal | ~15 digits | **Default decimal**: TIV, loss, ratios |
| `Currency` | Money | 4 decimal places, exact | Premium, EMI, accounting |
| `Decimal` | Exact decimal | Via CDec(Variant) only | Precise finance when needed |
| `String` | Text | Up to ~2 billion chars | Names, codes, paths |
| `Date` | Date/time | 100–9999 years | Run date, policy dates |
| `Variant` | Anything | 16+ bytes | Cell values, arrays from Range, unknown data |
| `Object` | Any object reference | 4/8 bytes | Generic; prefer specific type |
| Specific object | Worksheet, Range, Dictionary… | — | IntelliSense + compile checking |

### Why type choice matters
- **Speed:** Long/Double calculations are much faster than Variant.
- **Safety:** `Dim lngCount As Long` + text assignment = immediate error, not silent bug.
- **Memory:** Variant arrays from `rng.Value` are the fast way to read sheets:
  ```vba
  Dim arrData As Variant
  arrData = ws.Range("A1:H10000").Value   ' one read, super fast
  ' arrData(row, col), 1-based both dimensions
  ```

### Special values: `Empty`, `Null`, `Nothing`

| Value | Meaning | Test |
|---|---|---|
| `Empty` | Variant never assigned / blank cell | `IsEmpty(x)` |
| `Null` | No valid data (database) | `IsNull(x)` — comparisons with Null give Null, not True/False |
| `Nothing` | Object reference pointing nowhere | `If obj Is Nothing Then` |
| `""` | Empty string, length 0 | `Len(strX) = 0` (faster than `= ""`) |
| `0` / `False` | Numeric zero / Boolean false; False = 0, True = -1 in VBA | |

⚠ Blank cell read into Variant = Empty. `CDbl(Empty)` = 0. `CStr(Empty)` = "".
Database field with no value = Null; `CStr(Null)` errors — guard with
`If IsNull(rs.Fields("State").Value) Then strState = "" Else ...`
or `strState = rs.Fields("State").Value & ""` trick.

### Type suffixes (old style — recognise, do not write)
`%` Integer, `&` Long, `!` Single, `#` Double, `@` Currency, `$` String.
Example old code: `Dim total#`. Modern code uses `As Double`.

### Literals — writing values directly
```vba
Dim dt As Date: dt = #12/30/2026#        ' date literal, US format inside # #
Dim strQ As String: strQ = "He said ""Hello"""   ' double quote inside string
Dim lngBig As Long: lngBig = &HFF        ' hex literal = 255
Dim dblSci As Double: dblSci = 1.5E6     ' scientific = 1,500,000
```

## 7. Constants you will use (built-in)

| Group | Examples |
|---|---|
| MsgBox buttons | vbOKOnly, vbYesNo, vbYesNoCancel, vbOKCancel |
| MsgBox icons | vbInformation, vbExclamation, vbCritical, vbQuestion |
| MsgBox results | vbYes, vbNo, vbCancel, vbOK |
| Text | vbCrLf (line break), vbTab, vbNullString, vbNewLine |
| Compare | vbBinaryCompare, vbTextCompare |
| File attr | vbDirectory, vbHidden, vbReadOnly |
| Excel | xlUp, xlDown, xlToLeft, xlToRight, xlCalculationManual, xlPasteValues |

**Why constants:** `MsgBox "Done", 64` means nothing to a reader;
`vbInformation` explains itself and cannot be mistyped silently.
