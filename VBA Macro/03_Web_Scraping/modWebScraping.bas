Attribute VB_Name = "modWebScraping"
Option Explicit
'====================================================================
' modWebScraping - GET/POST, HTML table to sheet, JSON API, pagination
' Respect site terms/robots.txt. Gentle rate. No captcha bypass.
'====================================================================

Function HttpGet(strUrl As String) As String
    On Error GoTo ErrHandler
    Dim http As Object: Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", strUrl, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
    http.setRequestHeader "Accept", "text/html,application/json"
    http.Send
    If http.Status = 200 Then
        HttpGet = http.responseText
    Else
        HttpGet = ""
        Debug.Print "HTTP error", http.Status, strUrl
    End If
    Exit Function
ErrHandler:
    Debug.Print "HttpGet error", Err.Number, Err.Description
    HttpGet = ""
End Function

Function HttpPostForm(strUrl As String, strBody As String) As String
    ' strBody example: "state=FL&year=2026"
    Dim http As Object: Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "POST", strUrl, False
    http.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.Send strBody
    If http.Status = 200 Then HttpPostForm = http.responseText
End Function

Sub ScrapeHtmlTableToSheet()
    ' Example: scrape first HTML table from a page into sheet "WebData"
    Dim strUrl As String
    strUrl = InputBox("Enter page URL with a table:", "Web Scraping", "https://example.com")
    If strUrl = "" Then Exit Sub
    Dim strHtml As String: strHtml = HttpGet(strUrl)
    If strHtml = "" Then MsgBox "No data. Check URL/internet.", vbExclamation: Exit Sub

    Dim doc As Object: Set doc = CreateObject("HTMLFile")
    doc.body.innerHTML = strHtml
    Dim tables As Object: Set tables = doc.getElementsByTagName("table")
    If tables.Length = 0 Then MsgBox "No table found on page.", vbExclamation: Exit Sub

    Dim tbl As Object: Set tbl = tables(0)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("WebData")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add: ws.Name = "WebData"
    End If
    ws.Cells.Clear
    Dim r As Long, c As Long
    For r = 0 To tbl.Rows.Length - 1
        For c = 0 To tbl.Rows(r).Cells.Length - 1
            ws.Cells(r + 1, c + 1).Value = Trim(tbl.Rows(r).Cells(c).innerText)
        Next c
    Next r
    ws.Columns.AutoFit
    MsgBox "Table scraped: " & tbl.Rows.Length & " rows.", vbInformation
End Sub

Sub ScrapeByClassAndId()
    Dim strHtml As String: strHtml = HttpGet("https://example.com")
    Dim doc As Object: Set doc = CreateObject("HTMLFile")
    doc.body.innerHTML = strHtml
    ' By ID
    Dim el As Object
    On Error Resume Next
    Set el = doc.getElementById("main-title")
    If Not el Is Nothing Then Debug.Print "Title:", el.innerText
    ' By class
    Dim items As Object: Set items = doc.getElementsByClassName("price")
    Dim i As Long
    For i = 0 To items.Length - 1
        Debug.Print "Price", i, items(i).innerText
    Next i
    ' All links
    Dim links As Object: Set links = doc.getElementsByTagName("a")
    For i = 0 To links.Length - 1
        Debug.Print links(i).innerText, links(i).href
    Next i
    On Error GoTo 0
End Sub

Sub JsonApiExample()
    ' Public JSON API example pattern (replace URL with your API)
    Dim strJson As String
    strJson = HttpGet("https://api.exchangerate.host/latest?base=USD")
    If strJson = "" Then MsgBox "API failed", vbExclamation: Exit Sub
    Debug.Print Left(strJson, 500)
    ' Extract simple values with JsonGetValue from mod11_Advanced
    ' Debug.Print JsonGetValue(strJson, "base")
End Sub

Sub PaginationExample()
    ' Loop pages until empty. Wait between requests (gentle).
    Dim lngPage As Long, strHtml As String
    For lngPage = 1 To 5
        strHtml = HttpGet("https://example.com/data?page=" & lngPage)
        If strHtml = "" Then Exit For
        Debug.Print "Page", lngPage, "chars", Len(strHtml)
        Application.Wait Now + TimeValue("00:00:02")  ' 2 sec pause
    Next lngPage
End Sub

Sub WinHttpWithTimeout()
    Dim http As Object: Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 5000, 5000, 10000, 10000  ' resolve, connect, send, receive ms
    http.Open "GET", "https://example.com", False
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.Send
    Debug.Print http.Status, Left(http.responseText, 200)
End Sub
