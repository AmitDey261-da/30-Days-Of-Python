# VBA Syntax Reference — What, Why, When, Example

For **Amit Dey**. Simple English. Every VBA syntax element explained:
**What is it? What is it used for? Why use it? When use it? Example. Common mistake.**

> How to read this guide: for every item, first read the one-line meaning,
> then the example. Type the example in Excel (Alt+F11), run it with F5,
> change values, break it, fix it. That is how syntax becomes permanent memory.
>
> Files in this folder:
> - `00_Syntax_Reference_Guide.md` — this master guide (structure, declarations, procedures, control flow, operators, data types, statements, objects/events, errors)
> - `01_Functions_Descriptive.md` — every built-in function, group by group
> - `02_Operators_DataTypes_Descriptive.md` — operators, precedence, data types in deep detail
> - `15_Syntax_Demos.bas` — runnable demo Subs for every syntax element; import and run one by one
> - `03_Excel_Object_Model_Descriptive.md` — every Excel object/property/method: Application, Workbook, Worksheet, Range, Chart, PivotTable, Table, Shape, Validation, ConditionalFormatting, Name, Sort, Filter
> - `04_WorksheetFunctions_And_Formulas.md` — every major worksheet function (lookup, SUMIFS, text, date, financial, statistical, logical), A1 vs R1C1, $ references, array formulas, structured references
> - `05_UserForm_Controls_Descriptive.md` — every UserForm control with properties, methods, events
> - `06_Constants_Enums_Errors.md` — all VBA/Excel/ADODB constants and enums, complete error-number table
> - `07_ADODB_Web_Objects_Descriptive.md` — ADODB Connection/Recordset/Command, XMLHTTP/WinHttp, HTMLDocument, FileSystemObject, Dictionary, RegExp, Collection and helper objects
> - `16_Object_Model_Demos.bas` — 20 runnable demos for the object model and helper objects

---

## 1. Program structure — the top of every module

### 1.1 `Option Explicit` ⭐ (you asked this one)

- **What:** A line written at the very top of a module, before any code.
  It tells VBA: "Every variable must be declared with `Dim` before use."
- **Why use:** Without it, a typing mistake creates a silent new empty variable.
  Example: you write `dblTotalLoss = 5000` then later `dblTotalLos` (one `s` missing).
  Without `Option Explicit`, VBA makes a new empty variable, your total becomes 0,
  and you get a wrong report with **no error message**. With it, VBA stops and
  says "Variable not defined" — it catches your spelling mistake for you.
- **When use:** Always. Every module, every UserForm, every class. No exception.
  Professional rule number 1.
- **Syntax:**
  ```vba
  Option Explicit
  ```
- **Example:**
  ```vba
  Option Explicit
  Sub TestExplicit()
      Dim dblPremium As Double
      dblPremium = 12500
      ' dblPremum = 99   ' <- spelling mistake: VBA will ERROR here. Good!
      MsgBox dblPremium
  End Sub
  ```
- **Common mistake:** Writing it after a `Sub`. It must be at the top, before all procedures.
- **Interview answer:** "`Option Explicit` forces variable declaration, so spelling
  mistakes become compile errors instead of silent wrong results. I use it in every module."
- **Tip:** VBA Editor > Tools > Options > Editor tab > tick **Require Variable Declaration**.
  Then every new module gets `Option Explicit` automatically.

### 1.2 `Option Base 0` / `Option Base 1`

- **What:** Sets the default first index of arrays declared without a lower bound.
- **Why:** Some people like arrays starting at 1 (like Excel rows), VBA default is 0.
- **When:** Rarely. Better practice: always write the bounds yourself, e.g. `Dim arr(1 To 10)`.
  Then `Option Base` does not matter and your code is clear to every reader.
- **Example:** `Option Base 1` then `Dim arr(5)` means indexes 1 to 5.
- **Common mistake:** Mixing modules with different `Option Base` — very confusing bugs.

### 1.3 `Option Compare Binary` / `Option Compare Text`

- **What:** Controls how text comparison works in that module.
  `Binary` = case-sensitive ("A" <> "a", default). `Text` = case-insensitive ("A" = "a").
- **Why:** For matching state names or client names typed in different cases.
- **When:** Use `Text` only when you truly want case-insensitive `=`, `Like`, `InStr`.
  Otherwise keep default `Binary` and use `UCase(...)` where needed — more visible.
- **Example:** With `Option Compare Text`, `"Florida" = "FLORIDA"` returns True.

### 1.4 `Option Private Module`

- **What:** Hides the module's public procedures from other workbooks/projects.
- **Why:** Your helper macros stay private to your workbook; other files cannot call them.
- **When:** In add-ins and professional tools where you do not want to expose internals.

### 1.5 `Attribute VB_Name = "modName"`

- **What:** A hidden line at the top of an exported `.bas` file that stores the module name.
- **Why:** When you import the `.bas` file, Excel knows what to name the module.
- **When:** You never type it. Excel writes it on export, reads it on import.
  If you open a `.bas` file in Notepad you will see it — do not delete it.

### 1.6 Comments: `'` (apostrophe) and `Rem`

- **What:** Text after `'` is a comment — VBA ignores it. `Rem` is the old BASIC way.
- **Why:** Explain *why* the code exists, for future you and for your team.
- **When:** Above every procedure (purpose, inputs, output) and at tricky lines.
- **Example:**
  ```vba
  ' Calculate loss ratio = losses / premium. Guard against zero premium.
  If dblPremium > 0 Then dblLossRatio = dblLosses / dblPremium
  Rem This is also a comment (old style, rarely used now)
  ```
- **Common mistake:** Commenting *what* every line does ("add 1 to counter") — noise.
  Comment the reason, the business rule, the danger.

### 1.7 Line continuation: ` _` (space + underscore)

- **What:** Continues one long statement on the next line.
- **Why:** Readability. Long SQL strings and long conditions become easy to read.
- **When:** Any line longer than the screen.
- **Example:**
  ```vba
  strSQL = "SELECT State, SUM(TIV) AS TotalTIV " & _
           "FROM Exposure " & _
           "GROUP BY State"
  ```
- **Common mistake:** Forgetting the space before `_`, or putting a comment after `_`.

### 1.8 Line labels

- **What:** A name followed by colon, e.g. `ErrHandler:` — a jump target for `GoTo`.
- **Why:** Error handling and cleanup sections.
- **When:** Almost only for `On Error GoTo ErrHandler` and `CleanExit:`.
- **Example:** See Section 4.10 error handling.

### 1.9 Colon `:` — many statements on one line

- **What:** Separates statements on one line: `x = 1 : y = 2`.
- **Why:** Short grouped assignments.
- **When:** Sparingly. One statement per line is clearer and easier to debug (F8 step).

---

## 2. Declarations — creating variables and constants

### 2.1 `Dim` ⭐ (you asked this one)

- **What:** **Dim** = Dimension. It **declares** (creates) a variable and reserves memory.
- **Why use:** Without declaration VBA does not know the variable's type or size.
  Declaring with a type catches wrong data early and makes code faster and readable.
- **When use:** Before using any variable. At the top of the procedure, grouped logically.
- **Syntax:**
  ```vba
  Dim variableName As DataType
  Dim variableName As DataType, otherName As DataType
  ```
- **Example:**
  ```vba
  Dim strState As String        ' text, e.g. "Florida"
  Dim lngPolicyCount As Long    ' whole number, e.g. 15234
  Dim dblTIV As Double          ' decimal number, e.g. 1250000.75
  Dim dtRunDate As Date         ' date, e.g. #12/30/2026#
  Dim wsData As Worksheet       ' object reference (needs Set later)
  ```
- **Naming habit (prefix):** `str` String, `lng` Long, `int` Integer, `dbl` Double,
  `cur` Currency, `bln` Boolean, `dt` Date, `ws` Worksheet, `wb` Workbook,
  `rng` Range, `arr` Array, `obj` Object, `col` Collection.
- **Common mistake 1:** `Dim a, b As Long` — only `b` is Long; `a` becomes Variant.
  Write `Dim a As Long, b As Long`.
- **Common mistake 2:** Using `Integer` for row numbers. Excel has 1,048,576 rows;
  Integer stops at 32,767 → Overflow error. **Always use `Long` for rows/counts.**
- **Interview answer:** "`Dim` declares a variable with a data type. I always declare
  with explicit types, and I use `Long` instead of `Integer` for row numbers."

### 2.2 `Const` — constant

- **What:** A value that never changes during the run.
- **Why:** One place to change a magic number; code reads like English.
- **When:** Sheet names, file paths, tax rates, thresholds, column numbers.
- **Example:**
  ```vba
  Const SHEET_DATA As String = "Exposure"
  Const MAX_TIV As Double = 500000000
  Const COL_STATE As Long = 3
  ```
- **Common mistake:** Trying to change a Const at runtime — compile error. That is the point.

### 2.3 `Public` and `Private` (module level)

- **What:** Scope = where a variable/procedure can be seen.
  `Private` (or `Dim` at module top) = only inside this module.
  `Public` = visible to all modules in the workbook.
- **Why:** Hide internals (`Private`), share only what is needed (`Public`).
- **When:** Module-level settings shared by many Subs → `Private` module variable.
  A value needed across modules → `Public` in one clearly named module.
- **Example:**
  ```vba
  ' At top of module, outside any Sub:
  Private m_strRunId As String     ' only this module sees it
  Public g_dblExchangeRate As Double  ' whole workbook sees it (use rarely)
  ```
- **Common mistake:** Making everything Public — any code can change it, bugs become
  impossible to trace. Default Private; promote only with a reason.

### 2.4 `Static` — variable that remembers

- **What:** A local variable that keeps its value between calls of the procedure.
- **Why:** Counters, caching, "run only once" flags without a module variable.
- **When:** Rare but elegant: count how many times a function was called.
- **Example:**
  ```vba
  Function CallCount() As Long
      Static lngCount As Long   ' remembers value between calls
      lngCount = lngCount + 1
      CallCount = lngCount
  End Function
  ```
- **Common mistake:** Forgetting it never resets until workbook closes / code resets.

### 2.5 `ReDim` and `Preserve` — resize an array

- **What:** `Dim arr() As String` creates a dynamic array with no size.
  `ReDim arr(1 To 100)` gives it size. `ReDim Preserve arr(1 To 200)` grows it
  **keeping existing values**. Without `Preserve`, old values are erased.
- **Why:** You do not know the data size in advance (e.g. number of Florida locations).
- **When:** Building lists in a loop; reading unknown-size data.
- **Example:**
  ```vba
  Dim arrStates() As String
  Dim lngN As Long
  lngN = 0
  ' inside loop when a new state is found:
  lngN = lngN + 1
  ReDim Preserve arrStates(1 To lngN)
  arrStates(lngN) = "Florida"
  ```
- **Common mistake:** `ReDim Preserve` can only change the **last** dimension of a
  multi-dimension array. Also, Preserve in a tight loop is slow — grow in blocks.

### 2.6 `As` — type declaration keyword

- **What:** `Dim x As Long` — `As` connects the name to its type.
  Also used in `For Each cell As Range`? No — `For Each` variable is declared before.
  Also `Function F() As Double` declares the return type.
- **Why:** Type safety + IntelliSense for objects.
- **When:** Every declaration. No type = Variant (slow, hides bugs).

### 2.7 `Set` — assign an object reference

- **What:** Normal values use `=`. **Objects** (Worksheet, Range, Dictionary,
  Recordset) must use `Set`, because you are storing a *reference* (address),
  not copying a value.
- **Why:** Without `Set`, VBA tries to copy the object's default property — error
  or silent wrong behaviour.
- **When:** Every object assignment.
- **Example:**
  ```vba
  Dim ws As Worksheet
  Set ws = ThisWorkbook.Worksheets("Exposure")
  Dim rng As Range
  Set rng = ws.Range("A1:D100")
  Set ws = Nothing   ' release the reference when done
  ```
- **Common mistake:** `ws = Worksheets("Data")` without Set → "Object variable or
  With block variable not set" or type mismatch. Interview favourite!

### 2.8 `Let` — old value assignment

- **What:** `Let x = 5` is the ancient form of `x = 5`. `Let` is optional and unused.
- **Why know it:** Property procedures: `Property Let` (set a value) vs
  `Property Set` (set an object). See 3.7.

### 2.9 `New` — create a new object instance

- **What:** Creates a fresh instance of a class/collection/form.
- **Example:**
  ```vba
  Dim colStates As Collection
  Set colStates = New Collection
  Dim frm As New frmMain   ' auto-instancing form (use carefully)
  ```
- **Common mistake:** `Dim col As New Collection` (auto-instancing) — if you
  `Set col = Nothing`, next use silently creates a new empty one. Prefer
  declare + `Set ... = New` in two steps; behaviour is predictable.

### 2.10 `Type ... End Type` — user-defined type (UDT)

- **What:** Group related fields into one custom structure.
- **Why:** One variable carries a whole record: policy id, state, TIV, premium.
- **When:** Structured data in arrays; cleaner than parallel arrays.
- **Example:**
  ```vba
  Type ExposureRecord
      PolicyId As String
      State As String
      TIV As Double
      Premium As Double
  End Type
  ' usage:
  Dim rec As ExposureRecord
  rec.State = "Florida"
  rec.TIV = 2500000
  ```
- **Note:** UDTs cannot be passed to some functions / stored in Collections easily.
  For rich behaviour use a **Class module** instead (see `clsExposureRecord.cls`).

### 2.11 `Enum ... End Enum` — named numbers

- **What:** A list of named constants with automatic numbers.
- **Why:** `StatusApproved` reads better than `2`, and typos are caught.
- **When:** Status codes, column indexes, report types.
- **Example:**
  ```vba
  Enum PolicyStatus
      StatusPending = 1
      StatusApproved = 2
      StatusRejected = 3
  End Enum
  ```

### 2.12 `Declare` and `PtrSafe` — Windows API

- **What:** Calls functions inside Windows DLLs (e.g. `Sleep`, `GetTickCount64`).
  `PtrSafe` is required on 64-bit Excel; `LongPtr` is the pointer-sized type.
- **Why:** Pause execution, precise timing, window control — things VBA alone cannot do.
- **When:** Advanced only. Wrong Declare can crash Excel.
- **Example:**
  ```vba
  Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
  ' usage: Sleep 1000   ' pause 1 second
  ```

### 2.13 `Implements` — interface in a class

- **What:** A class promises to provide the methods of an interface class.
- **Why:** Polymorphism: many classes, one common contract.
- **When:** Advanced design; interview bonus topic, rarely needed in daily Excel work.

### 2.14 `Event` and `RaiseEvent` — custom events

- **What:** A class/UserForm declares `Public Event DataLoaded(...)`;
  other code with `WithEvents` receives it; `RaiseEvent DataLoaded` fires it.
- **Why:** Decoupled communication: form announces "done", module reacts.
- **When:** Professional UserForm/class design.

### 2.15 `WithEvents`

- **What:** Declares an object variable whose events you want to handle.
- **Example:** `Private WithEvents m_ws As Worksheet` then
  `Private Sub m_ws_Change(ByVal Target As Range)` runs on any change.
- **Why:** React to events of objects you create at runtime.

---

## 3. Procedures — Sub, Function, and friends

### 3.1 `Sub ... End Sub` ⭐ (you asked this one)

- **What:** A **Sub**routine: a block of code that *does an action*.
  It does not return a value. `End Sub` marks where the block finishes.
- **Why use:** Organise work into named, reusable steps: `LoadData`, `CleanData`,
  `BuildReport`. A macro you run from Alt+F8 or a button is a `Sub` with no arguments.
- **When use:** Actions: read file, format sheet, send email, refresh pivot.
  If you need a calculated result back, use a `Function` instead.
- **Syntax:**
  ```vba
  [Public|Private] Sub Name([arguments])
      ' statements
  End Sub
  ```
- **Example:**
  ```vba
  Sub SayHello()
      MsgBox "Hello Amit"
  End Sub

  Sub AddPremium(ByVal dblAmount As Double)
      Debug.Print "Premium added: " & dblAmount
  End Sub
  ```
- **Common mistake:** Expecting a Sub to return a value. Use Function, or pass a
  `ByRef` argument that the Sub fills.
- **Interview answer:** "A Sub performs an action and returns nothing; a Function
  performs a calculation and returns a value."

### 3.2 `End Sub` ⭐

- **What:** The closing line of a Sub. VBA jumps back to the caller here.
- **Why:** Every `Sub` must have exactly one `End Sub`.
- **Common mistake:** Missing `End Sub` → compile error "Expected End Sub".
  Also do not confuse with `Exit Sub` (leave early) or `End` (kill everything, avoid).

### 3.3 `Function ... End Function`

- **What:** Like a Sub, but **returns a value** by assigning to its own name.
- **Why:** Reusable calculations; can also be used as a worksheet formula (UDF)
  if Public in a standard module.
- **When:** Loss ratio, EMI, age calculation, validation checks returning True/False.
- **Example:**
  ```vba
  Function LossRatio(ByVal dblLosses As Double, ByVal dblPremium As Double) As Double
      If dblPremium = 0 Then
          LossRatio = 0
      Else
          LossRatio = dblLosses / dblPremium
      End If
  End Function
  ' usage:  dblLR = LossRatio(800000, 1000000)   ' 0.8
  ' in sheet cell: =LossRatio(A2,B2)
  ```
- **Common mistake:** Forgetting to assign the return value → returns 0/empty.

### 3.4 `Call` — call a procedure

- **What:** Old-style explicit call: `Call AddPremium(5000)`.
  Modern style drops Call: `AddPremium 5000` or `x = LossRatio(1, 2)`.
- **Why know it:** Reading old code. With `Call`, arguments need parentheses.
  Without `Call`, a Sub call must NOT use parentheses around arguments
  (parentheses would force ByVal evaluation — subtle bug source).

### 3.5 `Exit Sub` / `Exit Function` / `Exit For` / `Exit Do`

- **What:** Leave the procedure/loop immediately.
- **Why:** Guard clauses: if input invalid, exit early instead of deep nesting.
- **Example:**
  ```vba
  Sub ProcessFile(ByVal strPath As String)
      If Len(strPath) = 0 Then Exit Sub   ' nothing to do
      ' ... main work ...
  End Sub
  ```
- **Common mistake:** Exiting without cleanup (ScreenUpdating left off).
  Use a `CleanExit:` label pattern for important procedures.

### 3.6 Arguments: `ByVal`, `ByRef`, `Optional`, `ParamArray`

- **`ByVal`** — pass a **copy**. Changes inside do not affect caller's variable.
  **Default choice** for inputs. Safe.
- **`ByRef`** — pass the **original**. Changes inside change caller's variable.
  This is VBA's default if you write nothing — dangerous! Always write ByVal/ByRef.
  Use ByRef only when the procedure must return extra values through arguments.
- **`Optional`** — argument may be omitted; give a default:
  `Sub Report(Optional ByVal strState As String = "ALL")`
  Check with `IsMissing` for Optional Variant without default.
- **`ParamArray`** — unlimited arguments as an array:
  `Function TotalPremium(ParamArray amounts() As Variant) As Double`
- **Named arguments:** `LossRatio(dblPremium:=1000000, dblLosses:=800000)` —
  order-free, self-documenting; very useful for Excel methods with many parameters.
- **Example:**
  ```vba
  Sub DemoByRef(ByRef lngCounter As Long)
      lngCounter = lngCounter + 1   ' caller's variable changes
  End Sub
  ```

### 3.7 `Property Get / Let / Set` — class properties

- **What:** Controlled access to class data.
  `Property Get` reads a value, `Property Let` writes a value,
  `Property Set` writes an object reference.
- **Why:** Validation in one place: premium can never be negative.
- **Example:**
  ```vba
  ' In a class module:
  Private m_dblPremium As Double
  Public Property Get Premium() As Double
      Premium = m_dblPremium
  End Property
  Public Property Let Premium(ByVal dblValue As Double)
      If dblValue < 0 Then Err.Raise vbObjectError + 1, , "Premium cannot be negative"
      m_dblPremium = dblValue
  End Property
  ```

### 3.8 `Public` / `Private` / `Friend` procedures

- `Public Sub` — callable from anywhere (and visible in Alt+F8 if no arguments).
- `Private Sub` — only inside this module/form/class. Helper procedures should be Private.
- `Friend` — public inside the project, hidden outside it (class modules).

### 3.9 `Static` procedure

- `Static Sub Counter()` — all local variables keep values between calls.
  Same idea as Static variable (2.4), applied to whole procedure.

---

## 4. Control flow — decisions and loops

### 4.1 `If ... Then ... ElseIf ... Else ... End If`

- **What:** Run code only when a condition is True.
- **Why:** Business rules: if TIV > limit, flag it; if state = Florida, apply factor.
- **Syntax:**
  ```vba
  If condition Then
      ' runs when True
  ElseIf otherCondition Then
      ' runs when first False, this True
  Else
      ' runs when all False
  End If
  ```
- **Example:**
  ```vba
  If dblLossRatio > 1 Then
      strFlag = "Loss making"
  ElseIf dblLossRatio > 0.8 Then
      strFlag = "Watch"
  Else
      strFlag = "Healthy"
  End If
  ```
- **One-line form:** `If dblPremium = 0 Then Exit Sub` (no End If needed).
- **Common mistake:** Using `=` for comparison is correct in VBA (no `==` like Python).
  Also VBA evaluates **both sides** of `And`/`Or` — no short-circuit! Guard like:
  `If Not ws Is Nothing Then If ws.Name = "Data" Then ...` nested, not combined.

### 4.2 `Select Case ... Case ... Case Else ... End Select`

- **What:** Compare one value against many possibilities.
- **Why:** Cleaner than long ElseIf chains for status codes, grades, state groups.
- **Example:**
  ```vba
  Select Case strState
      Case "Florida", "Texas", "Louisiana"
          dblFactor = 1.50   ' hurricane states
      Case "California"
          dblFactor = 1.30   ' earthquake
      Case Else
          dblFactor = 1.00
  End Select
  ' Numeric ranges also work:
  Select Case dblTIV
      Case Is > 10000000: strBand = "Large"
      Case 1000000 To 10000000: strBand = "Medium"
      Case Else: strBand = "Small"
  End Select
  ```

### 4.3 `For ... Next` (counted loop) and `Step`

- **What:** Repeat a known number of times. `Step` sets increment (can be negative).
- **Why:** Loop rows 2 to last row; loop months 1 to 12.
- **Example:**
  ```vba
  Dim lngRow As Long
  For lngRow = 2 To lngLastRow
      ' process row lngRow
  Next lngRow

  For lngRow = lngLastRow To 2 Step -1   ' backwards: safe for deleting rows
      If Cells(lngRow, 1).Value = "" Then Rows(lngRow).Delete
  Next lngRow
  ```
- **Common mistake:** Deleting rows in a forward loop skips rows. Always delete backwards.

### 4.4 `For Each ... In ... Next`

- **What:** Loop every item in a collection/array: worksheets, cells, files, dictionary keys.
- **Why:** No index management; clean and safe.
- **Example:**
  ```vba
  Dim ws As Worksheet
  For Each ws In ThisWorkbook.Worksheets
      Debug.Print ws.Name
  Next ws

  Dim varKey As Variant
  For Each varKey In dictStates.Keys
      Debug.Print varKey, dictStates(varKey)
  Next varKey
  ```
- **Common mistake:** Modifying a collection while looping it (deleting sheets inside
  For Each over Worksheets) — collect names first, delete after.

### 4.5 `Do While / Do Until ... Loop`

- **What:** Repeat while/until a condition. Condition can be tested at top
  (`Do While ... Loop`) or bottom (`Do ... Loop While ...`, runs at least once).
- **Why:** Unknown count: read file until EOF, search until found, retry until success.
- **Example:**
  ```vba
  Do While Not EOF(intFile)
      Line Input #intFile, strLine
      ' process strLine
  Loop
  ```
- **Common mistake:** Infinite loop — condition never changes. Always ensure progress;
  press **Ctrl+Break** to stop a runaway macro.

### 4.6 `While ... Wend`

- **What:** Old BASIC loop, same as `Do While`. No `Exit While` exists.
- **When:** Reading legacy code only. Write `Do While ... Loop` in new code.

### 4.7 `GoTo` and labels

- **What:** Jump to a label in the same procedure.
- **Why:** Error handler entry and single cleanup exit.
- **When:** Only for error handling pattern. General GoTo spaghetti is unprofessional.
- **Example:** See 4.10.

### 4.8 `GoSub ... Return`

- **What:** Old BASIC local subroutine inside a procedure.
- **When:** Legacy code only. Use a separate Private Sub/Function instead.

### 4.9 `End` and `Stop` — danger words

- **`End`** — stops ALL code immediately, resets all variables, no cleanup.
  **Never use** in professional code. Use `Exit Sub`.
- **`Stop`** — pauses execution like a breakpoint, opens editor. Debugging only;
  remove before delivery.

### 4.10 Error handling: `On Error GoTo`, `On Error Resume Next`, `Resume`

- **What:** Decide what happens when a runtime error occurs.
  - `On Error GoTo ErrHandler` — jump to label; professional default.
  - `On Error Resume Next` — ignore error, continue next line. Use only for a
    small known-risk line, then check `Err.Number`, then restore `On Error GoTo 0`.
  - `On Error GoTo 0` — turn off active handler (errors crash visibly again).
  - `Resume` — retry the line that failed. `Resume Next` — continue after it.
  - `Err` object: `Err.Number`, `Err.Description`, `Err.Source`, `Err.Clear`,
    `Err.Raise` (create your own error).
- **Why:** Files missing, sheets renamed, SQL down — production code must fail
  gracefully, restore Excel settings, and tell the user clearly.
- **Professional pattern (memorise):**
  ```vba
  Sub SafeProcess()
      On Error GoTo ErrHandler
      Application.ScreenUpdating = False
      ' ... main work ...
  CleanExit:
      Application.ScreenUpdating = True
      Exit Sub
  ErrHandler:
      MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
      Resume CleanExit
  End Sub
  ```
- **Common mistake:** Blanket `On Error Resume Next` at top of everything —
  hides all bugs, produces silently wrong reports. Interview red flag.

### 4.11 `With ... End With`

- **What:** Shortcut for repeated object reference.
- **Why:** Cleaner, faster, fewer typos.
- **Example:**
  ```vba
  With wsData.Range("A1")
      .Value = "State"
      .Font.Bold = True
      .Interior.Color = RGB(31, 78, 120)
      .Font.Color = vbWhite
  End With
  ```
- **Note:** Leading dot `.Value` means "of the With object". Forgetting the dot
  refers to the active sheet — classic bug.

---

## 5. Statements — commands that do things

### 5.1 `Debug.Print` ⭐ (you asked "print")

- **What:** Prints values to the **Immediate Window** in VBA Editor (Ctrl+G to show).
- **Why:** Debugging without popups. Check variables while code runs.
- **When:** Development and testing. End users never see it.
- **Example:**
  ```vba
  Debug.Print "State=" & strState & " TIV=" & dblTIV
  Debug.Print lngRow, strPolicyId   ' comma = tab zones; semicolon = tight
  ```
- **Interview:** "I use Debug.Print with the Immediate Window for tracing,
  breakpoints and the Locals/Watch windows for inspection."

### 5.2 `Print #` — write to a text file

- **What:** `Print #fileNumber, text` writes a line to an opened text file.
- **Why:** Create CSV/log/TXT output from VBA.
- **Example:**
  ```vba
  Dim intFile As Integer
  intFile = FreeFile
  Open "C:\Reports\log.txt" For Output As #intFile
  Print #intFile, "Run started " & Now
  Print #intFile, "Florida,1250000"
  Close #intFile
  ```
- **Note:** `Print #` writes values plainly. `Write #` adds quotes/commas (CSV-safe
  for text with commas). Know the difference.

### 5.3 `Open ... For Output/Input/Append As #n` and `Close #n`

- **What:** Open a file channel. `Output` = overwrite/create, `Append` = add to end,
  `Input` = read. `Close` flushes and releases.
- **Why:** Logs, CSV export/import without Excel sheets.
- **Common mistake:** Forgetting `Close` — file stays locked, data may not flush.
  Always close in cleanup/error handler.

### 5.4 `Input #`, `Line Input #`, `Write #`

- `Line Input #n, strLine` — read one whole line (CSV reading).
- `Input #n, a, b` — read comma-separated values into variables.
- `Write #n, a, b` — write with quotes around text, commas between.
- **When:** Simple text/CSV processing. For complex CSV use QueryTable/Power Query/ADODB.

### 5.5 File statements: `Kill`, `Name`, `MkDir`, `RmDir`, `ChDir`, `ChDrive`, `FileCopy`

- `Kill path` — delete file (no Recycle Bin! Careful).
- `Name old As new` — rename/move file or folder.
- `MkDir path` / `RmDir path` — create/remove folder (RmDir only if empty).
- `ChDir path` / `ChDrive "D"` — change current folder/drive.
- `FileCopy source, dest` — copy file.
- **Why:** Report housekeeping: archive old files, create dated output folders.
- **Modern alternative:** FileSystemObject (`Scripting.FileSystemObject`) — richer.

### 5.6 `MsgBox` and `InputBox` (functions used as statements)

- `MsgBox "Done", vbInformation, "Report"` — show message; buttons/icons via constants
  (`vbYesNo`, `vbExclamation`); return value tells which button was clicked.
- `InputBox("Enter state:", "Filter")` — ask user for text. Returns "" on Cancel.
- **When:** Confirmations, simple input. For rich input use a UserForm.

### 5.7 `Beep`, `SendKeys`, `AppActivate`, `Shell`

- `Beep` — system beep. Rare.
- `SendKeys "keys"` — simulate keystrokes. Fragile; avoid in professional code.
- `AppActivate "title"` — focus another window. With Shell/SendKeys legacy automation.
- `Shell "notepad.exe", vbNormalFocus` — start external program.
- **Interview:** "I avoid SendKeys; I use object models and APIs instead — reliable."

### 5.8 `Randomize` and `Rnd`

- `Randomize` seeds the random generator (call once). `Rnd` returns 0 to <1.
- **Example:** dice 1–6: `Int(Rnd * 6) + 1`. Simulation/teaching data.

### 5.9 `Erase`

- **What:** Frees a dynamic array's memory / resets fixed array elements.
- **When:** After processing very large arrays.

### 5.10 `LSet` / `RSet` / `Mid` statement

- `LSet strVar = "text"` left-aligns in fixed-length string; `RSet` right-aligns.
- `Mid(strVar, start, length) = "XX"` replaces characters inside a string in place.
- **When:** Fixed-width file formats. Rare; know they exist.

### 5.11 Assignment forms summary

| Form | Use |
|---|---|
| `x = value` | Normal value (Let, implicit) |
| `Set obj = reference` | Object reference |
| `Set obj = Nothing` | Release object |
| `x = x + 1` | Update using old value |

---

## 6. Excel objects and events — syntax you will use daily

### 6.1 Object hierarchy syntax

```vba
Application.Workbooks("Report.xlsm").Worksheets("Exposure").Range("A1").Value
```
- `ThisWorkbook` = workbook containing the code (safe). `ActiveWorkbook` = whichever
  is focused (dangerous if user clicks elsewhere). Prefer `ThisWorkbook`.
- `ActiveSheet`, `ActiveCell`, `Selection` — depend on user focus; avoid in robust code.
  Work with explicit `ws`/`rng` variables instead.

### 6.2 `Range` and `Cells` syntax

```vba
ws.Range("A1")              ' single cell
ws.Range("A1:D100")         ' block
ws.Cells(lngRow, lngCol)    ' row/column numbers — best inside loops
ws.Range(ws.Cells(2, 1), ws.Cells(lngLastRow, 8))  ' dynamic block
rng.Offset(1, 0)            ' one row down
rng.Resize(10, 4)           ' change size
rng.Value / rng.Value2      ' Value2 is faster, no date/currency conversion
rng.Formula = "=SUM(B2:B100)"
rng.NumberFormat = "#,##0.00"
```
- **Last row pattern (memorise):**
  `lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row`

### 6.3 Workbook events (in `ThisWorkbook` module)

| Event | Fires when | Typical use |
|---|---|---|
| `Workbook_Open` | File opens | Show UserForm, refresh data, set settings |
| `Workbook_BeforeClose(Cancel)` | Before closing | Confirm, save, cleanup; `Cancel = True` stops close |
| `Workbook_BeforeSave` | Before saving | Stamp run date, validate |
| `Workbook_SheetChange` | Any sheet changes | Audit log |
| `Workbook_NewSheet` | Sheet added | Apply standard formatting |

```vba
Private Sub Workbook_Open()
    frmMain.Show
End Sub
```

### 6.4 Worksheet events (in sheet module)

| Event | Fires when | Typical use |
|---|---|---|
| `Worksheet_Change(Target)` | Cell edited | Validate input, dependent dropdown |
| `Worksheet_SelectionChange(Target)` | Cursor moves | Highlight row, show help |
| `Worksheet_Activate` / `Deactivate` | Sheet shown/left | Refresh, protect |
| `Worksheet_BeforeDoubleClick(Target, Cancel)` | Double-click | Drill-down; `Cancel=True` stops edit |
| `Worksheet_BeforeRightClick` | Right-click | Custom menu |

- **Critical pattern:** inside `Worksheet_Change`, turn off events before writing
  cells, else your own write fires Change again → infinite loop:
  ```vba
  Application.EnableEvents = False
  ' ... write cells ...
  Application.EnableEvents = True
  ```

### 6.5 UserForm and control events

| Event | Fires when |
|---|---|
| `UserForm_Initialize` | Form created in memory — load ComboBox lists here |
| `UserForm_Activate` | Form shown |
| `UserForm_QueryClose(Cancel, CloseMode)` | User tries to close (X button) — confirm |
| `UserForm_Terminate` | Form destroyed |
| `cmdRun_Click` | Button clicked — main action |
| `txtName_Change` | Text typed — live validation/search |
| `cboState_Change` / `_AfterUpdate` | Selection changed |
| `lstFiles_DblClick` | Double-click list item |

- `frmMain.Show` = modal (user must finish form first).
  `frmMain.Show vbModeless` = user can also click sheet.
- `Unload frmMain` destroys; `frmMain.Hide` only hides (values remain).

### 6.6 Application settings syntax (performance + safety)

```vba
Application.ScreenUpdating = False   ' no flicker, much faster
Application.Calculation = xlCalculationManual
Application.EnableEvents = False
Application.DisplayAlerts = False    ' suppress overwrite prompts (careful)
' ... work ...
Application.DisplayAlerts = True
Application.EnableEvents = True
Application.Calculation = xlCalculationAutomatic
Application.ScreenUpdating = True
```
**Rule:** whatever you turn off, restore in cleanup — even on error.

---

## 7. The `Err` object and error numbers

| Member | Meaning |
|---|---|
| `Err.Number` | Error code, 0 = no error |
| `Err.Description` | Human message |
| `Err.Source` | Where it came from |
| `Err.Clear` | Reset to 0 |
| `Err.Raise number, source, description` | Create your own error |

Common numbers: 9 Subscript out of range (bad array/sheet index),
13 Type mismatch, 53 File not found, 91 Object variable not set (missing Set),
1004 Application-defined error (Excel operation failed, e.g. bad range),
424 Object required, 438 Object doesn't support property/method,
6 Overflow (Integer too small — use Long), 11 Division by zero.

Custom errors: `Err.Raise vbObjectError + 1001, "modReport", "Premium is zero"`.

---

## 8. Quick syntax map — if you remember nothing else

```vba
Option Explicit                      ' force declarations

Public Sub RunReport()               ' action, no return value
    Dim ws As Worksheet              ' declare
    Set ws = ThisWorkbook.Worksheets("Exposure")   ' object needs Set
    Dim lngLastRow As Long
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    On Error GoTo ErrHandler         ' safety net
    Application.ScreenUpdating = False

    Dim lngRow As Long
    For lngRow = 2 To lngLastRow     ' counted loop
        If ws.Cells(lngRow, 3).Value = "Florida" Then
            Debug.Print "FL row " & lngRow   ' trace to Immediate Window
        End If
    Next lngRow

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
    Resume CleanExit
End Sub                             ' end of Sub
```

Every line above is explained in this guide. Master this skeleton and you can
build almost any professional macro by filling the middle.
