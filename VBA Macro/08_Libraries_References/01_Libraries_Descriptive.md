# VBA Libraries — Descriptive Reference (each library)

For every library: **reference name to tick** (early binding), **ProgID**
(late binding), **what / why / when**, **early + late example**, **common mistake**.
Simple English. Banking / CAT examples.

Reminder: early binding = tick reference, declare the real type.
Late binding = `Dim x As Object` + `CreateObject("ProgID")`. Ship late-bound.

---

## 1. Microsoft Scripting Runtime

- **Tick:** Microsoft Scripting Runtime
- **ProgIDs:** `Scripting.Dictionary`, `Scripting.FileSystemObject`
- **What:** Two everyday tools. **Dictionary** = key → value store (like Python
  `dict`). **FileSystemObject (FSO)** = files and folders (like Python `os`/`pathlib`).
- **Why:** Dictionary is the fastest way to group/count/lookup in VBA
  (reconciliation, exposure by state). FSO reads/writes text files, checks
  existence, lists folders — cleaner than old `Dir`/`Open` statements.
- **When:** almost every professional macro. Learn this first.

Early binding:
```vba
Dim dict As Scripting.Dictionary
Set dict = New Scripting.Dictionary
dict.Add "FL", 1250000
Debug.Print dict("FL")
```
Late binding:
```vba
Dim dict As Object
Set dict = CreateObject("Scripting.Dictionary")
dict.Add "FL", 1250000
Debug.Print dict("FL")

Dim fso As Object
Set fso = CreateObject("Scripting.FileSystemObject")
Debug.Print fso.FileExists("C:\Data\exposure.csv")
```
- **Common mistake:** `dict.Add` with a key that already exists → error 457.
  Check `If Not dict.Exists(key) Then dict.Add key, value`, or assign
  `dict(key) = value` to add-or-update. Also: reading `dict(missingKey)`
  silently **creates** that key with an empty value — test with `.Exists` first.

## 2. Microsoft ActiveX Data Objects (ADODB) + ADOX

- **Tick:** Microsoft ActiveX Data Objects 6.1 Library (or 2.8 for compatibility);
  ADOX = Microsoft ADO Ext. 6.0 for DDL and Security
- **ProgIDs:** `ADODB.Connection`, `ADODB.Recordset`, `ADODB.Command`,
  `ADODB.Stream`, `ADOX.Catalog`
- **What:** Database access. Connection = open the door, Recordset = rows of
  results, Command = parameterised query / stored procedure, Stream = binary/text
  stream, ADOX = create tables/databases structure.
- **Why:** Connect Excel to **SQL Server** (your real skill), Access, or even
  treat a CSV/Excel file as a database. Parameters prevent SQL injection.
- **When:** pulling exposure data from SQL Server into a report; writing results back.
  Full guide in `04_SQL_Server`.

Early binding:
```vba
Dim cn As ADODB.Connection
Set cn = New ADODB.Connection
cn.Open "Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DB;" & _
        "Integrated Security=SSPI;"
```
Late binding:
```vba
Dim cn As Object, rs As Object
Set cn = CreateObject("ADODB.Connection")
cn.Open "Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DB;" & _
        "Integrated Security=SSPI;"
Set rs = cn.Execute("SELECT State, SUM(TIV) AS TotalTIV FROM Exposure GROUP BY State")
Worksheets("Report").Range("A2").CopyFromRecordset rs
rs.Close: cn.Close
```
- **Common mistake:** building SQL with `& txtInput &` (SQL injection + quote
  errors). Use `ADODB.Command` with parameters. Also forgetting to close
  Recordset/Connection, and hard-coding passwords — prefer Windows Authentication.

## 3. Microsoft XML (MSXML2)

- **Tick:** Microsoft XML, v6.0
- **ProgIDs:** `MSXML2.XMLHTTP`, `MSXML2.ServerXMLHTTP`, `MSXML2.DOMDocument`
- **What:** HTTP requests (GET/POST) and XML document parsing.
- **Why:** VBA's `requests` library. Call web APIs, download data, parse XML.
- **When:** web scraping / API work. Full guide in `03_Web_Scraping`.

Early binding:
```vba
Dim http As MSXML2.XMLHTTP60
Set http = New MSXML2.XMLHTTP60
http.Open "GET", "https://example.com/data", False
http.Send
Debug.Print http.Status, Left(http.responseText, 100)
```
Late binding:
```vba
Dim http As Object
Set http = CreateObject("MSXML2.XMLHTTP")
http.Open "GET", "https://example.com/data", False
http.setRequestHeader "User-Agent", "Mozilla/5.0"
http.Send
If http.Status = 200 Then Debug.Print Left(http.responseText, 100)
```
- **Common mistake:** not checking `http.Status` (200 = OK) before using
  `responseText`; a 404 error page then gets parsed as if it were data.

## 4. Microsoft VBScript Regular Expressions

- **Tick:** Microsoft VBScript Regular Expressions 5.5
- **ProgID:** `VBScript.RegExp`
- **What:** Pattern matching in text — find policy numbers, clean names,
  validate emails/PIN codes, extract numbers. Python's `re`.
- **Why:** One pattern replaces pages of `InStr`/`Mid` code.
- **When:** data cleaning, validation, extracting codes from messy text.

Early binding:
```vba
Dim re As VBScript_RegExp_55.RegExp
Set re = New VBScript_RegExp_55.RegExp
re.Pattern = "\d{6}"
Debug.Print re.Test("PIN 734101")   ' True
```
Late binding:
```vba
Dim re As Object
Set re = CreateObject("VBScript.RegExp")
re.Pattern = "[A-Z]{2}\d{4}"        ' e.g. FL2026
re.Global = True
Dim m As Object
For Each m In re.Execute("Codes FL2026 and TX2025")
    Debug.Print m.Value
Next m
```
- **Common mistake:** forgetting `re.Global = True` when you want **all**
  matches (default returns only the first). VBA RegExp has no lookbehind.

## 5. Microsoft Outlook Object Library

- **Tick:** Microsoft Outlook 16.0 Object Library (version matches your Office)
- **ProgID:** `Outlook.Application`
- **What:** Control Outlook — create/send email, read inbox, calendar, contacts.
- **Why:** "Email this report to the client" button; reading report-request emails.
- **When:** reporting automation. Always show the email first (`.Display`)
  unless the user explicitly wants auto-send.

Early binding:
```vba
Dim olApp As Outlook.Application, olMail As Outlook.MailItem
Set olApp = New Outlook.Application
Set olMail = olApp.CreateItem(olMailItem)
olMail.To = "team@example.com"
olMail.Subject = "Exposure report"
olMail.Display
```
Late binding:
```vba
Dim olApp As Object, olMail As Object
On Error Resume Next
Set olApp = GetObject(, "Outlook.Application")
On Error GoTo 0
If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
Set olMail = olApp.CreateItem(0)          ' 0 = olMailItem
olMail.To = "team@example.com"
olMail.Subject = "Exposure report"
olMail.Attachments.Add ThisWorkbook.FullName
olMail.Display                            ' user checks, then sends
```
- **Common mistake:** using `.Send` immediately — a bug then emails the wrong
  people. Use `.Display` during development. Outlook security prompts may
  appear when reading addresses; that is normal.

## 6. Microsoft Word Object Library

- **Tick:** Microsoft Word 16.0 Object Library
- **ProgID:** `Word.Application`
- **What:** Create/edit Word documents from Excel — client reports, letters,
  mail-merge style documents with tables and formatting.
- **When:** Excel calculates, Word presents. Example: CAT loss report document
  generated from exposure summary.

Early binding:
```vba
Dim wdApp As Word.Application, wdDoc As Word.Document
Set wdApp = New Word.Application
Set wdDoc = wdApp.Documents.Add
wdDoc.Content.Text = "Florida exposure summary"
wdApp.Visible = True
```
Late binding:
```vba
Dim wdApp As Object, wdDoc As Object
Set wdApp = CreateObject("Word.Application")
Set wdDoc = wdApp.Documents.Add
wdDoc.Content.Text = "Florida exposure summary"
wdApp.Visible = True
```
- **Common mistake:** leaving invisible Word processes running. Always
  `wdDoc.Close` / `wdApp.Quit` in cleanup, or set `Visible = True` so the
  user owns the document.

## 7. Microsoft PowerPoint Object Library

- **Tick:** Microsoft PowerPoint 16.0 Object Library
- **ProgID:** `PowerPoint.Application`
- **What:** Build slides from Excel — copy charts/tables into a presentation.
- **When:** monthly management deck generated from data.

Early binding:
```vba
Dim ppApp As PowerPoint.Application, ppPres As PowerPoint.Presentation
Set ppApp = New PowerPoint.Application
Set ppPres = ppApp.Presentations.Add
ppPres.Slides.Add 1, ppLayoutTitle
```
Late binding:
```vba
Dim ppApp As Object, ppPres As Object
Set ppApp = CreateObject("PowerPoint.Application")
ppApp.Visible = True
Set ppPres = ppApp.Presentations.Add
ppPres.Slides.Add 1, 1        ' 1 = ppLayoutTitle
```
- **Common mistake:** PowerPoint must be **visible** before many operations;
  `ppApp.Visible = True` first, unlike Word/Excel which work hidden.

## 8. Microsoft Access Object Library

- **Tick:** Microsoft Access 16.0 Object Library
- **ProgID:** `Access.Application`
- **What:** Control Access — run queries/macros, import/export tables.
  For simply reading/writing Access **data**, ADODB (Section 2) is enough;
  this library is for automating the Access application itself.
- **When:** legacy team databases, running saved Access queries from Excel.

Early binding:
```vba
Dim acApp As Access.Application
Set acApp = New Access.Application
acApp.OpenCurrentDatabase "C:\Data\Exposure.accdb"
acApp.DoCmd.RunSQL "DELETE FROM TempTable"
acApp.Quit
```
Late binding:
```vba
Dim acApp As Object
Set acApp = CreateObject("Access.Application")
acApp.OpenCurrentDatabase "C:\Data\Exposure.accdb"
acApp.DoCmd.RunSQL "DELETE FROM TempTable"
acApp.Quit
```
- **Common mistake:** using this when ADODB would do — opening the whole Access
  app is slower and needs Access installed on the user's PC.

## 9. Microsoft Internet Controls (legacy warning)

- **Tick:** Microsoft Internet Controls
- **ProgID:** `InternetExplorer.Application`
- **What:** Automate the old Internet Explorer browser.
- **Warning:** Internet Explorer is **retired**. This library is legacy; many
  sites no longer work in it, and it may not exist on new Windows installs.
  **Do not build new work on it.** Use MSXML2/WinHttp (Sections 3, 10) for
  HTTP, and parse HTML with `htmlfile` or string/RegExp methods.
- **When:** only maintaining very old macros. Interview answer: "IE automation
  is deprecated; I use XMLHTTP/WinHttp instead."

```vba
' Legacy pattern — shown only so you recognise it in old code:
Dim ie As Object
Set ie = CreateObject("InternetExplorer.Application")
ie.Visible = True
ie.Navigate "https://example.com"
```

## 10. Microsoft WinHTTP Services

- **Tick:** Microsoft WinHTTP Services, version 5.1
- **ProgID:** `WinHttp.WinHttpRequest.5.1`
- **What:** HTTP requests like MSXML2.XMLHTTP, with better proxy, timeout and
  client-certificate support.
- **Why/when:** corporate networks with proxies, HTTPS APIs, long downloads
  where you must set timeouts.

Early binding:
```vba
Dim http As WinHttp.WinHttpRequest
Set http = New WinHttp.WinHttpRequest
http.Open "GET", "https://example.com/data", False
http.Send
Debug.Print http.Status
```
Late binding:
```vba
Dim http As Object
Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
http.SetTimeouts 5000, 5000, 10000, 30000   ' resolve, connect, send, receive (ms)
http.Open "GET", "https://example.com/data", False
http.Send
Debug.Print http.Status, Left(http.ResponseText, 100)
```
- **Common mistake:** mixing up `responseText` (XMLHTTP, small r) and
  `ResponseText` (WinHttp, capital R) — VBA is case-insensitive so both work,
  but keep each library's style for readability. Always check `Status`.

## 11. Shell32 and WScript.Shell

- **Tick:** Microsoft Shell Controls And Automation (Shell32);
  Windows Script Host Object Model (WScript.Shell)
- **ProgIDs:** `Shell.Application`, `WScript.Shell`
- **What:** Windows shell tasks — special folders (Desktop, Documents),
  zip/unzip, run programs, read environment variables, registry (careful),
  create shortcuts. Python's `subprocess` + `os.environ`.
- **When:** find user's Documents folder, run a Python script from Excel,
  zip a report folder.

Early binding:
```vba
Dim sh As Shell32.Shell
Set sh = New Shell32.Shell
Debug.Print sh.Namespace(5).Self.Path   ' 5 = My Documents
```
Late binding:
```vba
Dim wsh As Object
Set wsh = CreateObject("WScript.Shell")
Debug.Print wsh.ExpandEnvironmentStrings("%USERPROFILE%")
Debug.Print wsh.SpecialFolders("Desktop")
' Run a program and wait:  wsh.Run "notepad.exe", 1, True
```
- **Common mistake:** `Shell` function vs `Shell.Application` vs `WScript.Shell`
  are three different things. Built-in `Shell("...")` just launches a program
  and does not wait; `WScript.Shell.Run ..., True` waits for completion.

## 12. ADODB Stream

- **Tick:** Microsoft ActiveX Data Objects (same as Section 2)
- **ProgID:** `ADODB.Stream`
- **What:** Read/write text and binary streams with encoding control (UTF-8!).
- **Why:** VBA's old `Open ... Print #` writes ANSI and mangles special
  characters. ADODB.Stream writes proper **UTF-8** files and can download
  binary files from HTTP responses.
- **When:** exporting CSV with ₹/é characters, saving downloaded files.

```vba
Dim stm As Object
Set stm = CreateObject("ADODB.Stream")
stm.Type = 2                 ' 2 = adTypeText
stm.Charset = "utf-8"
stm.Open
stm.WriteText "State,TIV" & vbCrLf & "FL,1250000"
stm.SaveToFile "C:\Data\out.csv", 2   ' 2 = adSaveCreateOverWrite
stm.Close
```
- **Common mistake:** forgetting `stm.Open` before `WriteText`, and forgetting
  the overwrite flag `2` in `SaveToFile` (without it, saving over an existing
  file errors).

## 13. Microsoft Forms 2.0 (MSForms)

- **Tick:** Microsoft Forms 2.0 Object Library (ticked automatically when you
  insert a UserForm)
- **ProgID:** none for direct creation — forms are designed in the editor.
- **What:** UserForm and all controls (TextBox, ComboBox, ListBox…).
  Full guide in `02_UserForms` and `07_Syntax_Reference/05_...`.
- **Why/when:** every professional input screen, file picker, dashboard form.
- **Common mistake:** MSForms controls are 32/64-bit sensitive in old files;
  if a form "can't load an object", recreate the form in the current Excel.
  Also: `Hide` keeps values, `Unload` destroys them.

```vba
' MSForms types appear when the reference is present:
Dim txt As MSForms.TextBox
Set txt = frmMain.Controls("txtState")
Debug.Print txt.Value
```

## 14. Solver and Analysis ToolPak

- **Tick:** Solver (add-in reference appears after enabling the Solver add-in);
  Analysis ToolPak functions are worksheet functions.
- **ProgID:** none — these are Excel add-ins, called as functions.
- **What:** **Solver** = optimisation (find best inputs for a target, with
  constraints). **Analysis ToolPak** = statistics functions (regression,
  histogram, moving average) via `Application.Run "ATPVBAEN.XLAM!..."` patterns,
  and extra worksheet functions.
- **When:** pricing/optimisation problems, statistical analysis without Python.
- **Setup:** File > Options > Add-ins > Excel Add-ins > tick **Solver Add-in**
  and **Analysis ToolPak**. Then Tools > References shows **Solver**.

```vba
' After enabling Solver add-in + ticking its reference:
SolverReset
SolverOk SetCell:="$B$10", MaxMinVal:=1, ByChange:="$B$2:$B$5"  ' 1 = maximise
SolverSolve UserFinish:=True
```
- **Common mistake:** code fails on a colleague's PC because Solver add-in is
  not enabled there. Check `AddIns("Solver Add-in").Installed` and enable it
  in code, or warn the user clearly.

## 15. Microsoft Office Object Library

- **Tick:** Microsoft Office 16.0 Object Library (usually already ticked)
- **ProgID:** none — objects come from `Application` (e.g. `Application.FileDialog`).
- **What:** Shared Office features: **FileDialog** (professional open/save/folder
  pickers), CommandBars/Ribbon customisation, `MsoFileDialogType` constants.
- **When:** every "Select file" button (sample project uses this).

```vba
Dim fd As FileDialog
Set fd = Application.FileDialog(msoFileDialogFilePicker)
fd.Filters.Clear
fd.Filters.Add "Excel and CSV", "*.xlsx;*.xlsm;*.csv"
If fd.Show = -1 Then Debug.Print fd.SelectedItems(1)
```
Late-bound constants: `msoFileDialogFilePicker = 3`, `msoFileDialogFolderPicker = 4`,
`msoFileDialogSaveAs = 2`.
- **Common mistake:** `Application.GetOpenFilename` is simpler for one file;
  FileDialog is better for folders, multi-select and custom filters. Do not
  mix them up in interviews — explain when each fits.

## 16. CDO (Collaboration Data Objects) — email without Outlook

- **Tick:** Microsoft CDO for Windows 2000 Library
- **ProgID:** `CDO.Message`
- **What:** Send email through an SMTP server directly, without Outlook.
- **When:** server/scheduled macros where Outlook is not available or not logged in.
- **Warning:** needs real SMTP server settings from your IT team; many companies
  block it. Never hard-code mailbox passwords. Prefer Outlook automation
  (Section 5) for normal desktop work.

```vba
Dim msg As Object
Set msg = CreateObject("CDO.Message")
msg.From = "reports@example.com"
msg.To = "team@example.com"
msg.Subject = "Exposure report"
msg.TextBody = "Please find the report attached."
' msg.AddAttachment "C:\Data\report.xlsx"
' Configure SMTP via msg.Configuration.Fields(...) then msg.Send
```
- **Common mistake:** expecting it to work with no SMTP configuration — it will
  not. Gmail/Office365 need authentication and usually app passwords/OAuth,
  which CDO does not handle well.

## 17. WMI (Windows Management Instrumentation)

- **Tick:** Microsoft WMI Scripting V1.2 Library (optional; late binding common)
- **ProgID:** special moniker `winmgmts:` — not a normal CreateObject name.
- **What:** Ask Windows about itself: computer name, OS, disks, running
  processes, installed printers, network adapters.
- **When:** diagnostics, "which PC/user ran this macro" logging, disk-space checks.

```vba
Dim wmi As Object, items As Object, it As Object
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
Set items = wmi.ExecQuery("SELECT Caption FROM Win32_OperatingSystem")
For Each it In items
    Debug.Print it.Caption
Next it
```
- **Common mistake:** WMI queries are SQL-like (WQL) but not full SQL — no
  JOINs. Keep queries simple, and expect company policies to block some classes.

---

## Quick decision table

| Need | Use | ProgID |
|---|---|---|
| Key-value store / grouping | Dictionary | `Scripting.Dictionary` |
| Files and folders | FileSystemObject | `Scripting.FileSystemObject` |
| SQL Server / database | ADODB | `ADODB.Connection` |
| Web API / scraping | XMLHTTP or WinHttp | `MSXML2.XMLHTTP` / `WinHttp.WinHttpRequest.5.1` |
| Pattern matching | RegExp | `VBScript.RegExp` |
| Send email (desktop) | Outlook | `Outlook.Application` |
| Word report / PowerPoint deck | Word / PowerPoint | `Word.Application` / `PowerPoint.Application` |
| UTF-8 file writing | ADODB.Stream | `ADODB.Stream` |
| File picker dialog | Office FileDialog | via `Application.FileDialog` |
| Optimisation | Solver add-in | reference after enabling add-in |
| System information | WMI | `winmgmts:` |

**Interview one-liner:** "Each library can be early-bound through
Tools > References for IntelliSense, or late-bound with CreateObject and its
ProgID for portability. I develop early-bound and ship late-bound."
