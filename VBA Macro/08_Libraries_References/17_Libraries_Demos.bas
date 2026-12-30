Attribute VB_Name = "Libraries_Demos"
Option Explicit
'=====================================================================
' 17_Libraries_Demos.bas
' Runnable demos for VBA libraries / references, ALL late binding
' (Dim As Object + CreateObject), so NO reference ticking is needed
' and the file runs on any Windows Excel.
'
' HOW TO USE:
'   Alt+F11 > File > Import File > choose this .bas file.
'   Click inside any Sub, press F5, read the Immediate Window (Ctrl+G).
'
' SAFETY: no real email is sent, no real server is contacted.
' Outlook/SQL/HTTP demos show the pattern only (commented or guarded).
' Companion reading: 00_VBA_Libraries_Guide.md, 01_Libraries_Descriptive.md
'=====================================================================

'---------------------------------------------------------------------
' 1. Scripting.Dictionary
' WHAT: key -> value store (Python dict).
' WHY: grouping, counting, fast lookup. Reconciliation, exposure by state.
' WHEN: almost every data macro.
'---------------------------------------------------------------------
Public Sub Demo01_Dictionary()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    ' Add-or-update pattern (safe, no error 457):
    dict("FL") = dict("FL") + 1250000
    dict("TX") = dict("TX") + 640000
    dict("FL") = dict("FL") + 300000   ' FL total becomes 1550000

    Dim k As Variant
    For Each k In dict.Keys
        Debug.Print k, dict(k)
    Next k
    Debug.Print "FL exists?", dict.Exists("FL")
    Debug.Print "CA exists?", dict.Exists("CA")  ' Exists does NOT create the key
End Sub

'---------------------------------------------------------------------
' 2. Scripting.FileSystemObject
' WHAT: files and folders (Python os / pathlib).
' WHY: check existence, build paths, read/write text, list folders.
' WHEN: import/export, checking input files before processing.
'---------------------------------------------------------------------
Public Sub Demo02_FileSystemObject()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Debug.Print "Temp folder:", fso.GetSpecialFolder(2)   ' 2 = TemporaryFolder
    Debug.Print "This workbook exists?", fso.FileExists(ThisWorkbook.FullName)
    Debug.Print "Built path:", fso.BuildPath("C:\Data", "exposure.csv")
    Debug.Print "Extension:", fso.GetExtensionName("report.xlsx")
    Debug.Print "Base name:", fso.GetBaseName("report.xlsx")

    ' Write then read a small text file in Temp (safe, self-cleaning):
    Dim strPath As String, ts As Object
    strPath = fso.BuildPath(fso.GetSpecialFolder(2), "vba_demo.txt")
    Set ts = fso.CreateTextFile(strPath, True)
    ts.WriteLine "State,TIV"
    ts.WriteLine "FL,1550000"
    ts.Close

    Set ts = fso.OpenTextFile(strPath, 1)   ' 1 = ForReading
    Debug.Print "File content:" & vbCrLf & ts.ReadAll
    ts.Close
    fso.DeleteFile strPath
End Sub

'---------------------------------------------------------------------
' 3. VBScript.RegExp
' WHAT: pattern matching in text (Python re).
' WHY: validation and extraction in one pattern.
' WHEN: policy numbers, PIN codes, cleaning messy text.
'---------------------------------------------------------------------
Public Sub Demo03_RegExp()
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")

    re.Pattern = "\d{6}"                       ' exactly 6 digits
    Debug.Print "PIN valid?", re.Test("734101")

    re.Pattern = "[A-Z]{2}\d{4}"               ' like FL2026
    re.Global = True                           ' ALL matches, not just first
    For Each m In re.Execute("Codes FL2026, TX2025 and CA2024")
        Debug.Print "Found:", m.Value
    Next m

    re.Pattern = "\s+"                         ' one or more spaces
    re.Global = True
    Debug.Print "Cleaned:", re.Replace("Florida   exposure   report", " ")
End Sub

'---------------------------------------------------------------------
' 4. MSXML2.XMLHTTP / WinHttp — PATTERN ONLY (no real request sent)
' WHAT: HTTP GET/POST (Python requests).
' WHY: call web APIs, download data.
' WHEN: web scraping / API work. Always check Status = 200.
'---------------------------------------------------------------------
Public Sub Demo04_HttpPattern()
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    Debug.Print "XMLHTTP object created OK:", TypeName(http)

    Dim winHttp As Object
    Set winHttp = CreateObject("WinHttp.WinHttpRequest.5.1")
    Debug.Print "WinHttp object created OK:", TypeName(winHttp)

    ' Real usage pattern (uncomment only with a URL you are allowed to call):
    ' http.Open "GET", "https://example.com/data", False
    ' http.setRequestHeader "User-Agent", "Mozilla/5.0"
    ' http.Send
    ' If http.Status = 200 Then
    '     Debug.Print Left(http.responseText, 200)
    ' Else
    '     Debug.Print "HTTP error:", http.Status
    ' End If
End Sub

'---------------------------------------------------------------------
' 5. ADODB — PATTERN ONLY (no real server contacted)
' WHAT: database access (SQL Server, Access).
' WHY: pull exposure data into Excel, write results back.
' WHEN: reporting from SQL Server. Use parameters, never string-built SQL.
'---------------------------------------------------------------------
Public Sub Demo05_ADODBPattern()
    Dim cn As Object, rs As Object, cmd As Object
    Set cn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")
    Set cmd = CreateObject("ADODB.Command")
    Debug.Print "ADODB objects created OK:", TypeName(cn), TypeName(rs), TypeName(cmd)

    ' Real usage pattern (replace placeholders in YOUR copy only):
    ' cn.Open "Provider=SQLOLEDB;Data Source=YOUR_SERVER;" & _
    '         "Initial Catalog=YOUR_DB;Integrated Security=SSPI;"
    ' cmd.ActiveConnection = cn
    ' cmd.CommandText = "SELECT State, SUM(TIV) AS TotalTIV FROM Exposure " & _
    '                   "WHERE State = ? GROUP BY State"
    ' cmd.Parameters.Append cmd.CreateParameter("pState", 200, 1, 2, "FL")
    ' ' 200 = adVarChar, 1 = adParamInput
    ' Set rs = cmd.Execute
    ' Worksheets("Report").Range("A2").CopyFromRecordset rs
    ' rs.Close: cn.Close
End Sub

'---------------------------------------------------------------------
' 6. Outlook — PATTERN ONLY (no email created or sent)
' WHAT: automate Outlook mail/calendar.
' WHY: "email this report" button.
' WHEN: reporting automation. Use .Display first, .Send only when sure.
'---------------------------------------------------------------------
Public Sub Demo06_OutlookPattern()
    ' Pattern only — deliberately does not start Outlook:
    ' Dim olApp As Object, olMail As Object
    ' On Error Resume Next
    ' Set olApp = GetObject(, "Outlook.Application")   ' already open?
    ' On Error GoTo 0
    ' If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    ' Set olMail = olApp.CreateItem(0)                 ' 0 = olMailItem
    ' olMail.To = "team@example.com"
    ' olMail.Subject = "Exposure report"
    ' olMail.Attachments.Add ThisWorkbook.FullName
    ' olMail.Display                                   ' user checks, then sends
    Debug.Print "Outlook pattern is in the comments above. Nothing was sent."
End Sub

'---------------------------------------------------------------------
' 7. WScript.Shell
' WHAT: Windows shell — environment variables, special folders, run programs.
' WHY: find Desktop/Documents, run Python or other tools from Excel.
' WHEN: file paths that differ per user, launching external steps.
'---------------------------------------------------------------------
Public Sub Demo07_WScriptShell()
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Debug.Print "User profile:", wsh.ExpandEnvironmentStrings("%USERPROFILE%")
    Debug.Print "Computer:", wsh.ExpandEnvironmentStrings("%COMPUTERNAME%")
    Debug.Print "Desktop:", wsh.SpecialFolders("Desktop")
    Debug.Print "My Documents:", wsh.SpecialFolders("MyDocuments")
    ' Run and wait pattern:  wsh.Run "python C:\Scripts\clean.py", 1, True
End Sub

'---------------------------------------------------------------------
' 8. Shell.Application (Shell32)
' WHAT: Windows Explorer shell — special folders, zip/unzip.
' WHY: locate standard folders without hard-coding user names.
' WHEN: saving reports to Documents/Desktop on any PC.
'---------------------------------------------------------------------
Public Sub Demo08_ShellApplication()
    Dim sh As Object
    Set sh = CreateObject("Shell.Application")
    Debug.Print "Documents:", sh.Namespace(5).Self.Path    ' 5 = My Documents
    Debug.Print "Desktop:", sh.Namespace(0).Self.Path      ' 0 = Desktop
End Sub

'---------------------------------------------------------------------
' 9. ADODB.Stream — proper UTF-8 file writing
' WHAT: text/binary stream with encoding control.
' WHY: old Print # mangles special characters; Stream writes UTF-8.
' WHEN: exporting CSV with special characters, saving downloads.
'---------------------------------------------------------------------
Public Sub Demo09_ADODBStreamUtf8()
    Dim fso As Object, strPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    strPath = fso.BuildPath(fso.GetSpecialFolder(2), "vba_utf8_demo.csv")

    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2                    ' 2 = adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText "State,TIV" & vbCrLf & "FL,1550000"
    stm.SaveToFile strPath, 2       ' 2 = adSaveCreateOverWrite
    stm.Close

    Debug.Print "UTF-8 file written:", strPath, fso.FileExists(strPath)
    fso.DeleteFile strPath
End Sub

'---------------------------------------------------------------------
' 10. Application.FileDialog (Microsoft Office Object Library)
' WHAT: professional file/folder picker dialog.
' WHY: user selects input file instead of typing a path.
' WHEN: every import button. (This demo opens the dialog; Cancel is fine.)
'---------------------------------------------------------------------
Public Sub Demo10_FileDialog()
    Dim fd As Object
    Set fd = Application.FileDialog(3)   ' 3 = msoFileDialogFilePicker
    fd.Title = "Select exposure file"
    fd.Filters.Clear
    fd.Filters.Add "Excel and CSV", "*.xlsx;*.xlsm;*.csv"
    If fd.Show = -1 Then
        Debug.Print "Selected:", fd.SelectedItems(1)
    Else
        Debug.Print "User cancelled."
    End If
End Sub

'---------------------------------------------------------------------
' 11. System.Collections.ArrayList
' WHAT: resizable list with Sort/Reverse (from .NET, available via COM).
' WHY: sorting values without a worksheet.
' WHEN: quick sorted unique-ish lists. Dictionary is usually enough.
'---------------------------------------------------------------------
Public Sub Demo11_ArrayList()
    Dim list As Object, v As Variant
    Set list = CreateObject("System.Collections.ArrayList")
    list.Add "TX": list.Add "FL": list.Add "CA": list.Add "FL"
    list.Sort
    For Each v In list
        Debug.Print v
    Next v
    Debug.Print "Contains FL?", list.Contains("FL")
End Sub

'---------------------------------------------------------------------
' 12. WMI — ask Windows about itself
' WHAT: system information queries (OS, disks, processes).
' WHY: logging which PC/user ran a macro, diagnostics.
' WHEN: support/debug information in professional tools.
'---------------------------------------------------------------------
Public Sub Demo12_WMI()
    Dim wmi As Object, items As Object, it As Object
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set items = wmi.ExecQuery("SELECT Caption FROM Win32_OperatingSystem")
    For Each it In items
        Debug.Print "Operating system:", it.Caption
    Next it
    Debug.Print "User:", Environ$("USERNAME"), " PC:", Environ$("COMPUTERNAME")
End Sub

'---------------------------------------------------------------------
' 13. Early vs Late binding — same Dictionary, both styles
' WHAT: the two ways to use every library.
' WHY: early = IntelliSense while developing; late = portable when sharing.
' WHEN: develop early, ship late. (Early version needs the reference
'       ticked, so it is shown in comments to keep this file runnable.)
'---------------------------------------------------------------------
Public Sub Demo13_EarlyVsLateBinding()
    ' EARLY (needs Tools > References > Microsoft Scripting Runtime):
    ' Dim dictEarly As Scripting.Dictionary
    ' Set dictEarly = New Scripting.Dictionary

    ' LATE (no reference needed — used everywhere in this package):
    Dim dictLate As Object
    Set dictLate = CreateObject("Scripting.Dictionary")
    dictLate("AAL") = 4200000
    Debug.Print "Late-bound Dictionary works:", dictLate("AAL")
End Sub
