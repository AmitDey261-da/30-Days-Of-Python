# 07 — ADODB, Web and Helper Objects, Descriptive

For Amit. Simple English. Every external object a professional VBA coder uses:
**What / Why / When**, properties, methods, example, mistake.
All examples use **late binding** (`CreateObject`) — runs without References ticked.
Early binding (`Dim cn As ADODB.Connection`) gives IntelliSense but needs reference
and can break across Excel versions. Professional compromise: develop early, ship late.

---

## 1. ADODB.Connection — connection to SQL Server / Access / Excel / CSV

**What:** pipe to database. **Why:** query SQL Server from Excel, no manual export.
**When:** exposure data in SQL, report automation, bulk load.

| Member | Meaning |
|---|---|
| `.ConnectionString` | Server/database/auth text. Windows auth: `Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DB;Integrated Security=SSPI;` Modern: `Provider=MSOLEDBSQL;Server=...;Database=...;Trusted_Connection=yes;` |
| `.Open` / `.Close` | Connect / disconnect. Check `.State = 1` (adStateOpen) before Close |
| `.Execute(SQL, RecordsAffected, Options)` | Run SQL; returns Recordset for SELECT; `adExecuteNoRecords` for INSERT/UPDATE/DELETE |
| `.BeginTrans / .CommitTrans / .RollbackTrans` | Transaction: all-or-nothing. Why: half-loaded table = corrupt report |
| `.ConnectionTimeout / .CommandTimeout` | Seconds before giving up (default 15 / 30). Big query → raise CommandTimeout |
| `.Errors` collection | Detailed provider errors after failure |
| `.CursorLocation` | `adUseClient` (3) for RecordCount; `adUseServer` (2) streaming |
| `.OpenSchema(adSchemaTables)` | List tables/columns — metadata discovery |

Mistakes: real password in code (never — Windows auth); connection left open in error path
(close in cleanup label); string-built SQL with user input (SQL injection — use Parameters).

## 2. ADODB.Recordset — rows returned

| Member | Meaning |
|---|---|
| `.Open Source, Connection, CursorType, LockType` | Run query into recordset |
| `.EOF / .BOF` | Past last / before first row. Loop: `Do While Not rs.EOF ... rs.MoveNext: Loop` |
| `.MoveNext / MovePrevious / MoveFirst / MoveLast / Move n` | Navigate |
| `.Fields("State").Value` or `rs!State` or `rs.Fields(0).Value` | Cell value |
| `.Fields.Count`, `Fields(i).Name/.Type/.DefinedSize` | Column metadata |
| `.RecordCount` | Row count — only reliable with static/client cursor; else -1 |
| `.GetRows` | Whole recordset → 2D array (transposed! rows/cols swapped) |
| `.CopyFromRecordset` (Range method) | `ws.Range("A2").CopyFromRecordset rs` — fastest dump to sheet |
| `.AddNew / .Update / .Delete / .CancelUpdate` | Edit rows (needs updatable cursor/lock) |
| `.Filter` | Client-side filter string `"State='FL'"` |
| `.Sort` | Client-side sort `"TIV DESC"` |
| `.Find Criteria` | Find row in recordset |
| `.Close`, `.State` | Cleanup |
| `.AbsolutePosition / .Bookmark` | Position / save-return spot |

Mistakes: forgetting `MoveNext` = infinite loop; `RecordCount=-1` panic (cursor type);
GetRows array orientation surprise; editing with forward-only cursor.

## 3. ADODB.Command + Parameter — safe queries, stored procedures

**Why:** parameters prevent SQL injection and quoting bugs; stored proc = server logic reuse.

```vba
Dim cmd As Object, rs As Object
Set cmd = CreateObject("ADODB.Command")
With cmd
    .ActiveConnection = cn
    .CommandText = "SELECT State, SUM(TIV) AS TotalTIV FROM Exposure WHERE State = ? GROUP BY State"
    .CommandType = 1                       ' adCmdText
    .Parameters.Append .CreateParameter("pState", 202, 1, 2, "FL")  ' adVarWChar, input
    Set rs = .Execute
End With
```

Stored procedure: `.CommandType = 4` (adCmdStoredProc), `.CommandText = "usp_ExposureSummary"`,
output parameter direction 2, read `.Parameters("pTotal").Value` after Execute
(close recordset first for output params — classic trap).

`CreateParameter(Name, Type, Direction, Size, Value)` — size required for VarChar.

## 4. ADODB.Field

`.Name, .Value, .Type, .DefinedSize, .ActualSize, .Precision, .NumericScale`.
Loop fields to build header row dynamically:
```vba
For i = 0 To rs.Fields.Count - 1
    ws.Cells(1, i + 1).Value = rs.Fields(i).Name
Next i
```

---

## 5. MSXML2.XMLHTTP / WinHttp.WinHttpRequest — web requests

**What:** HTTP GET/POST from VBA. **Why:** scrape tables, call APIs, download CSV.
**When:** web scraping module, currency rates, API data.

| Member | Meaning |
|---|---|
| `.Open Method, URL, Async` | `"GET"`/`"POST"`, False = wait for response (synchronous, simple) |
| `.SetRequestHeader Name, Value` | `User-Agent`, `Content-Type: application/json`, `Authorization` |
| `.Send Body` | Send; POST body text/JSON |
| `.Status` | HTTP code: 200 OK, 404 not found, 403 forbidden, 500 server error. **Always check** |
| `.ResponseText` | Response as text (HTML/JSON/CSV) |
| `.ResponseBody` | Binary (download file/image → ADODB.Stream to save) |
| `.GetResponseHeader / GetAllResponseHeaders` | Headers, cookies |
| WinHttp only: `.SetTimeouts`, `.Option`, `.SetProxy`, `.WaitForResponse` | Timeouts/proxy control; WinHttp better for servers, XMLHTTP simpler |

Mistakes: no User-Agent → 403 blocked; scraping against site terms/robots — check first,
rate-limit yourself; assuming 200 without checking Status; HTTPS TLS issues on old Windows.

```vba
Dim http As Object
Set http = CreateObject("MSXML2.XMLHTTP")
http.Open "GET", "https://example.com/data.csv", False
http.SetRequestHeader "User-Agent", "Mozilla/5.0"
http.Send
If http.Status = 200 Then strText = http.ResponseText
```

## 6. HTMLDocument — parse scraped HTML

Create: `Set doc = CreateObject("HTMLFile")`, `doc.body.innerHTML = http.ResponseText`.
(Reference: Microsoft HTML Object Library for IntelliSense.)

| Member | Meaning |
|---|---|
| `doc.getElementById("id")` | One element by id |
| `doc.getElementsByTagName("table")` | All tables; `.Length`, item `(0)` |
| `doc.getElementsByClassName("price")` | By CSS class |
| `doc.querySelector / querySelectorAll` | CSS selectors (IE engine limits) |
| `element.innerText / innerHTML` | Text / HTML inside |
| `table.Rows(i).Cells(j).innerText` | Walk HTML table → sheet |
| `element.getAttribute("href")` | Link URL, image src |

Mistakes: site needs JavaScript/login — VBA HTTP gets empty shell (then Selenium/browser needed,
know the limit); HTML structure changes break scraper — code defensively, check Length.

JSON: VBA has no built-in parser. Options: manual parse with Split/InStr (small JSON),
VBA-JSON library (JsonConverter.bas, import), or ScriptControl eval (old, avoid).
Know this gap for interviews.

## 7. Scripting.FileSystemObject (FSO)

**What:** files/folders object model. **Why:** cleaner than Dir/Kill statements.

| Member | Meaning |
|---|---|
| `fso.FileExists(path) / FolderExists(path)` | Check before open — no error 53 |
| `fso.GetFile / GetFolder` | File/Folder object: `.Size, .DateLastModified, .Name, .Path` |
| `folder.Files / folder.SubFolders` | Collections to loop |
| `fso.CreateTextFile(path, overwrite)` | Write text: `.WriteLine`, `.Close` |
| `fso.OpenTextFile(path, 1)` | Read: `.ReadAll`, `.ReadLine`, `.AtEndOfStream` |
| `fso.CopyFile / MoveFile / DeleteFile` | Wildcards allowed `*.csv` |
| `fso.CreateFolder / DeleteFolder` | |
| `fso.GetExtensionName / GetBaseName / GetFileName / GetParentFolderName` | Path parts |
| `fso.BuildPath(folder, name)` | Join paths safely |
| `fso.GetSpecialFolder(2)` | Temp folder (0 Windows, 1 System, 2 Temp) |
| `fso.Drives` | Drives with `.AvailableSpace` |

Mistake: DeleteFile no recycle bin — gone forever. Confirm before delete loops.

## 8. Scripting.Dictionary — key/value store (interview star)

**What:** hash map. **Why:** lookup, counting, de-duplication, grouping — O(1) vs loop O(n).
**When:** reconciliation (previous vs current submission), unique states, summary by key.

| Member | Meaning |
|---|---|
| `dict.Add key, value` | Error 457 if key exists — check `.Exists(key)` first |
| `dict(key) = value` | Add or overwrite, no error |
| `dict.Exists(key)` | Key present? |
| `dict.Item(key)` / `dict(key)` | Read value. **Trap:** reading missing key creates it with Empty! |
| `dict.Keys / dict.Items` | Arrays of keys/values |
| `dict.Count` | Number of entries |
| `dict.Remove key / RemoveAll` | Delete |
| `dict.CompareMode = 1` | Case-insensitive keys (vbTextCompare). Set **before** adding items |

```vba
Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
dict.CompareMode = 1
Dim i As Long
For i = 2 To lngLast
    dict(ws.Cells(i, 1).Value) = dict(ws.Cells(i, 1).Value) + ws.Cells(i, 2).Value
Next i   ' total TIV by state in one pass
```

## 9. Collection — VBA built-in list

`Dim col As New Collection`, `col.Add item, key`, `col.Item(i/key)`, `col.Count`,
`col.Remove i`. Key optional, must be unique string. No Exists method (trap with On Error),
no sort. Dictionary usually better; Collection fine for object lists (dynamic control handlers).

## 10. VBScript.RegExp — pattern matching

| Member | Meaning |
|---|---|
| `.Pattern` | Regex: `"\d{4}-\d{2}-\d{2}"` date, `"[A-Z]{2}"` state code |
| `.Global = True` | All matches, not first |
| `.IgnoreCase = True` | Case-insensitive |
| `.Test(text)` | True/False match? |
| `.Execute(text)` | Matches collection: `.Count`, `(i).Value`, `SubMatches` groups |
| `.Replace(text, replacement)` | Pattern replace; `$1` group reference |

Why: validate policy numbers, extract titles, clean messy client text.
Mistake: greedy `.*` eats too much — use `.*?`.

## 11. Other helper objects worth knowing

| Object | Use |
|---|---|
| `ADODB.Stream` | Save binary download to file; read/write text with encoding (UTF-8) |
| `WScript.Shell` | Run programs, env vars `ExpandEnvironmentStrings("%USERPROFILE%")`, shortcuts, registry (careful) |
| `Shell.Application` | Folder picker dialog, zip files (`CopyHere`), file properties |
| `Outlook.Application` | Send email with attachment from macro — `CreateItem(0)`, `.To/.Subject/.Body/.Attachments.Add/.Send` |
| `Word.Application` | Generate Word report from Excel data |
| `MSXML2.DOMDocument` | Parse XML files/APIs |
| `System.Collections.ArrayList` (.NET) | Sortable list `.Sort`, `.Contains` — via CreateObject, Windows only |
| `System.Collections.SortedList / Queue / Stack` | .NET structures |
| `MSForms.DataObject` | Clipboard get/set text |
| `Scripting.Encoder` | Legacy, avoid |

Outlook trap: `.Send` security prompts / company policy; use `.Display` for review first.
Never auto-send mail without user seeing it — professional rule.

## Interview one-liners

- "Parameters, never string-built SQL — injection and quoting."
- "Dictionary for reconciliation: key lookup O(1), Exists check, CompareMode before Add."
- "Check HTTP Status before trusting ResponseText; set User-Agent; respect robots/terms."
- "Late binding ships safely across versions; early binding for IntelliSense while developing."
- "CopyFromRecordset is the fastest SQL-to-sheet dump."
