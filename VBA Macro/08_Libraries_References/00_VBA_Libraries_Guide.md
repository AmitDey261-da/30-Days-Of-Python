# VBA Libraries and References — Complete Guide

For **Amit Dey**. Simple English, with banking / CAT modelling examples.

## 1. Short answer: does VBA have libraries like Python?

**Not exactly.**

- **Python** has a package manager: `pip install pandas`. Thousands of libraries
  live on the internet (PyPI). You download and install them.
- **VBA** has **no pip, no package manager, no install command**. You cannot
  download a VBA library from the internet and install it like Python.

Instead, VBA uses **References**: ready-made libraries that are **already inside
Windows and Microsoft Office**. You only switch them ON for your workbook.

> Memory line: **Python = install libraries from internet.
> VBA = switch on references already in Windows.**

## 2. What is a Reference?

A Reference is a **type library** (a `.dll`, `.ocx` or `.tlb` file) that tells VBA:
"these objects exist, with these properties and methods."

Example: the **Microsoft Scripting Runtime** reference tells VBA about the
`Dictionary` and `FileSystemObject` objects. Without the reference, VBA does not
know those names while you type. With the reference, you get:

- **IntelliSense** — the helpful list that appears when you type a dot `.`
- **Compile-time checking** — VBA catches wrong method names before running
- **Named constants** — like `adOpenStatic` instead of the number `3`
- Slightly **faster** code

## 3. How to switch on a Reference (step by step)

1. Open your `.xlsm` workbook.
2. Press **Alt+F11** to open the VBA Editor.
3. Menu: **Tools > References…**
4. A list opens. Tick the library you want, for example
   **Microsoft Scripting Runtime**.
5. Click **OK**.
6. Now declare with the library name:
   ```vba
   Dim dict As Scripting.Dictionary
   Set dict = New Scripting.Dictionary
   ```
7. Save the workbook. The reference setting is saved **inside that workbook**.
   Every workbook has its own reference list.

If a library is not in the list, click **Browse…** and find its `.dll`/`.ocx`
file. This is rare; almost everything useful is already listed.

## 4. Early binding vs Late binding — the most important idea

There are **two ways** to use every library. Learn both; interviews ask this.

### 4.1 Early binding (reference ticked)

```vba
' Tools > References > tick "Microsoft Scripting Runtime"
Dim dict As Scripting.Dictionary
Set dict = New Scripting.Dictionary
dict.Add "FL", 1250000
```

- **What:** VBA knows the object type while you write code.
- **Why use:** IntelliSense, compile checking, named constants, faster.
- **When use:** while **learning** and while **developing** on your own machine.

### 4.2 Late binding (no reference needed)

```vba
Dim dict As Object
Set dict = CreateObject("Scripting.Dictionary")
dict.Add "FL", 1250000
```

- **What:** VBA only learns the object type **while the code runs**.
  `"Scripting.Dictionary"` is the object's **ProgID** (program ID, its registered name).
- **Why use:** the file works on **any computer**, even if that computer has a
  different library version. No "missing reference" errors for other users.
- **When use:** in the **final file you share** with team/client. This is the
  professional habit, and it is why the code in this package mostly uses
  `CreateObject`.

### 4.3 Pros and cons table

| Point | Early binding | Late binding |
|---|---|---|
| Reference tick needed | Yes | No |
| IntelliSense while typing | Yes | No |
| Compile-time error checking | Yes | No (errors appear at run time) |
| Named constants (e.g. `adOpenStatic`) | Yes | No — use numbers or define your own `Const` |
| Speed | Slightly faster | Slightly slower (rarely matters) |
| Works on other computers | Risky if versions differ | Safe |
| Best for | Learning, developing | Sharing the final file |

**Professional workflow:** develop with early binding (IntelliSense helps),
then convert to late binding before sharing:
change `Dim x As Scripting.Dictionary` → `Dim x As Object`,
`Set x = New Scripting.Dictionary` → `Set x = CreateObject("Scripting.Dictionary")`,
and replace named constants with numbers or your own `Const` declarations.

## 5. CreateObject and GetObject

- **`CreateObject("ProgID")`** — creates a **new** object.
  Example: `Set fso = CreateObject("Scripting.FileSystemObject")`
- **`GetObject`** — connects to an object that is **already open**, or opens a file.
  ```vba
  Dim xlApp As Object
  On Error Resume Next
  Set xlApp = GetObject(, "Excel.Application")  ' already-running Excel
  On Error GoTo 0
  If xlApp Is Nothing Then Set xlApp = CreateObject("Excel.Application")
  ```
  This "get it if open, create it if not" pattern is common for Outlook/Word.
- `GetObject("C:\Data\report.xlsx")` opens that file and returns its Workbook object.

**Common mistake:** forgetting `Set`. Objects always need `Set`:
`Set dict = CreateObject(...)`, never `dict = CreateObject(...)`.

## 6. ProgID table — names you will actually use

| Library / object | ProgID for `CreateObject` |
|---|---|
| Scripting Dictionary | `Scripting.Dictionary` |
| FileSystemObject | `Scripting.FileSystemObject` |
| ADODB Connection | `ADODB.Connection` |
| ADODB Recordset | `ADODB.Recordset` |
| ADODB Command | `ADODB.Command` |
| ADODB Stream | `ADODB.Stream` |
| ADOX Catalog | `ADOX.Catalog` |
| XML HTTP request | `MSXML2.XMLHTTP` (or `MSXML2.ServerXMLHTTP`) |
| XML document | `MSXML2.DOMDocument` |
| HTML document | `htmlfile` |
| WinHttp request | `WinHttp.WinHttpRequest.5.1` |
| RegExp | `VBScript.RegExp` |
| Outlook | `Outlook.Application` |
| Word | `Word.Application` |
| PowerPoint | `PowerPoint.Application` |
| Access | `Access.Application` |
| Excel (from outside) | `Excel.Application` |
| Shell (run programs, folders) | `WScript.Shell` |
| Shell32 (special folders, zip) | `Shell.Application` |
| CDO email | `CDO.Message` |
| WMI (system information) | `winmgmts:` (special moniker, see library file) |
| ArrayList | `System.Collections.ArrayList` |
| SortedList | `System.Collections.SortedList` |
| Queue / Stack | `System.Collections.Queue` / `System.Collections.Stack` |

ProgIDs are **case-insensitive** but write them exactly as shown for clarity.

## 7. "MISSING:" reference error — cause and fix

**Symptom:** Tools > References shows a ticked item starting with `MISSING:`,
and even simple functions like `Left`, `Format` or `Date` suddenly error with
"Can't find project or library".

**Cause:** the workbook was made on a computer with a library version that your
computer does not have (for example ADODB 6.1 vs 2.8, or a 64-bit/32-bit
mismatch), or an add-in file was moved/deleted.

**Fix:**
1. Alt+F11 → Tools > References.
2. **Untick** every item starting with `MISSING:`.
3. If you still need that library, tick the version available on your computer.
4. Debug > Compile VBAProject to confirm no errors.
5. Save.

**Prevention:** use late binding in shared files (Section 4.2). Late-bound code
can never produce a MISSING reference.

## 8. Version issues

- References are **version-specific**. Ticking "Microsoft ActiveX Data Objects
  6.1 Library" on your PC can break on a colleague's older PC.
- **Rule:** if you must early-bind, tick the **oldest version** that has the
  features you need (ADODB 2.8 is the classic safe choice). Newer Office usually
  opens older references fine; the reverse is not guaranteed.
- Office updates can silently upgrade a reference in your file. Another reason
  late binding is safer for distribution.

## 9. 32-bit vs 64-bit Office

- Some old libraries and ActiveX controls exist **only in 32-bit** and will not
  load in 64-bit Excel. You will see "Can't load an object" or MISSING errors.
- `Declare` API statements need `PtrSafe` and `LongPtr` in 64-bit VBA
  (covered in `01_Modules/11_Advanced_Expert.bas`).
- Check your version: File > Account > About Excel — it shows 32-bit or 64-bit.
- The libraries in this guide (Scripting, ADODB, MSXML, RegExp, WinHttp,
  Outlook/Word/PowerPoint) all work in both 32-bit and 64-bit Office.

## 10. Security and trust

- A reference itself is just a pointer; the **code** is what runs. Only enable
  macros in files you trust (Trust Center > Macro Settings >
  "Disable all macros with notification").
- `CreateObject` can start other programs (Outlook, Shell). That power is why
  macro viruses exist — and why companies block unsigned macros. Never write
  code that hides itself, downloads and runs unknown files, or sends email
  without the user knowing.
- Never hard-code passwords in code (SQL, email). Use Windows Authentication
  or ask the user at run time.
- Digitally signing your VBA project (Tools > Digital Signature) is the
  professional way to share macros inside a company.

## 11. Add-ins (.xlam) — VBA's closest thing to a Python package

An **add-in** is a macro workbook saved as `.xlam`. When loaded, its functions
and macros become available in **every** workbook, like an installed library.

**Install an add-in:**
1. File > Options > Add-ins > Manage: Excel Add-ins > Go…
2. Browse… → choose the `.xlam` file → tick it → OK.
   (Or copy it to `%AppData%\Microsoft\AddIns` and tick it in the list.)

**Make your own add-in:**
1. Write your reusable functions in a workbook.
2. File > Save As > **Excel Add-in (*.xlam)**.
3. Load it as above. Your functions now work in all workbooks.

**Difference from References:** a Reference gives you *objects* from Windows/Office;
an add-in gives you *someone's VBA code* (yours or a colleague's). A VBA project
can also reference another workbook's project (Tools > References > tick the
other open workbook) to reuse its modules — powerful, but fragile if files move.

Popular third-party add-ins exist (for example for JSON, as VBA has no built-in
JSON parser — the well-known free "VBA-JSON" module is imported as a `.bas`
file, exactly like the modules in this package). Importing a `.bas`/`.cls`
file **is** the VBA way of "installing a library".

## 12. Modern alternatives inside Excel

| Tool | What it is | When to use |
|---|---|---|
| **Power Query** | Built-in data cleaning/reshaping (Get & Transform), M language | Cleaning CSV/database/web data without VBA; repeatable refresh |
| **Power Pivot / Data Model** | Built-in database engine + DAX formulas | Millions of rows, relationships, measures |
| **Office Scripts** | TypeScript automation for Excel on the web | Cloud Excel, scheduled flows with Power Automate |
| **Python in Excel** | Real Python (pandas etc.) inside Excel cells, Microsoft 365 | Data analysis with Python libraries, results in the grid |
| **VBA** | This package | Desktop automation, UserForms, controlling Office apps, legacy files |

These do not replace VBA everywhere: UserForms, event handling and controlling
Outlook/Word from Excel are still VBA territory.

## 13. Python library → VBA equivalent

| Python | VBA equivalent | Notes |
|---|---|---|
| `pandas` | Power Query + Range arrays + Dictionary | No DataFrame in VBA; load range into a Variant array and loop |
| `requests` | `MSXML2.XMLHTTP` / `WinHttp.WinHttpRequest.5.1` | GET/POST, headers; see `03_Web_Scraping` |
| `re` | `VBScript.RegExp` | Similar patterns; no lookbehind |
| `os` / `pathlib` | `Scripting.FileSystemObject` + `Dir`, `MkDir`, `Kill` | Files, folders, paths |
| `sqlite3` / `sqlalchemy` | `ADODB` (Connection/Recordset/Command) | SQL Server, Access, even Excel/CSV as database |
| `openpyxl` | Excel object model itself | VBA lives inside Excel, no file parsing needed |
| `matplotlib` | `Chart` objects (`ChartObjects.Add`) | Native Excel charts |
| `json` | Manual parsing or imported VBA-JSON module | No built-in JSON in VBA — biggest gap |
| `datetime` | `Date`, `Now`, `DateAdd`, `DateDiff`, `Format` | Built-in functions |
| `collections.Counter` | `Scripting.Dictionary` counting loop | Group-by counting |
| `statistics` | `WorksheetFunction` (Average, StDev, Median…) | Call Excel functions from VBA |
| `smtplib` | Outlook automation or `CDO.Message` | CDO needs SMTP server details |
| `subprocess` | `Shell` function / `WScript.Shell` | Run external programs |
| `zipfile` | `Shell.Application` CopyHere | Basic zip/unzip |
| `logging` | `Debug.Print` + write to text file | Build your own small logger |

## 14. Learning order for this folder

1. Read this guide (Sections 4 and 6 until they are automatic).
2. Read `01_Libraries_Descriptive.md` library by library.
3. Import `17_Libraries_Demos.bas`, run each demo with F5, watch the
   Immediate Window (Ctrl+G).
4. Practise: convert one early-bound example to late binding yourself.

**Interview one-liner:** "VBA has no package manager; it uses COM References.
I develop with early binding for IntelliSense and ship with late binding via
CreateObject so the file runs on any machine without missing-reference errors."
