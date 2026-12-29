Attribute VB_Name = "mod11_Advanced"
Option Explicit
'====================================================================
' 11_Advanced_Expert - API, RegEx, JSON, XML, events, classes,
' recursion, performance, early/late binding, Outlook, Word, Timer
'====================================================================

'--- Windows API (PtrSafe for 64-bit Excel) ---
#If VBA7 Then
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Sub ApiDemo()
    Dim lngStart As Long: lngStart = GetTickCount
    Sleep 500
    Debug.Print "Waited ms:", GetTickCount - lngStart
End Sub

Sub RegExDemo()
    ' Late binding; early: Microsoft VBScript Regular Expressions 5.5
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\b[A-Z]{2}\b": re.Global = True   ' 2-letter state codes
    Dim matches As Object, m As Object
    Set matches = re.Execute("States FL TX LA and California CA")
    For Each m In matches
        Debug.Print m.Value
    Next m
    re.Pattern = "[^0-9]": re.Global = True
    Debug.Print "Digits only:", re.Replace("Rs. 87,000/-", "")  ' 87000
    ' Email pattern: ^[\w.-]+@[\w.-]+\.\w+$
End Sub

Sub JsonParseManual()
    ' VBA has no built-in JSON. Small manual extraction for simple JSON.
    ' For serious JSON use a VBA-JSON library (JsonConverter.bas) - import it.
    Dim strJson As String
    strJson = "{""state"":""FL"",""tiv"":1250000,""premium"":45000}"
    Debug.Print "State:", JsonGetValue(strJson, "state")
    Debug.Print "TIV:", JsonGetValue(strJson, "tiv")
End Sub

Function JsonGetValue(strJson As String, strKey As String) As String
    Dim lngPos As Long, lngEnd As Long
    lngPos = InStr(1, strJson, """" & strKey & """:")
    If lngPos = 0 Then JsonGetValue = "": Exit Function
    lngPos = lngPos + Len(strKey) + 3
    If Mid(strJson, lngPos, 1) = """" Then
        lngEnd = InStr(lngPos + 1, strJson, """")
        JsonGetValue = Mid(strJson, lngPos + 1, lngEnd - lngPos - 1)
    Else
        lngEnd = InStr(lngPos, strJson, ",")
        If lngEnd = 0 Then lngEnd = InStr(lngPos, strJson, "}")
        JsonGetValue = Mid(strJson, lngPos, lngEnd - lngPos)
    End If
End Function

Sub XmlDemo()
    Dim xml As Object: Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    xml.async = False
    xml.LoadXML "<portfolio><state code='FL'><tiv>1250000</tiv></state></portfolio>"
    Debug.Print xml.SelectSingleNode("//state/@code").Text
    Debug.Print xml.SelectSingleNode("//tiv").Text
End Sub

Function Factorial(n As Long) As Long
    ' Recursion: function calls itself. Always give stop condition.
    If n <= 1 Then Factorial = 1 Else Factorial = n * Factorial(n - 1)
End Function

Sub PerformanceDemo()
    Dim t As Double: t = Timer
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    ' Fast: array in memory
    Dim arr(1 To 10000, 1 To 3) As Variant, r As Long
    For r = 1 To 10000
        arr(r, 1) = r: arr(r, 2) = "FL": arr(r, 3) = r * 100
    Next r
    Range("A2").Resize(10000, 3).Value = arr
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Done in " & Format(Timer - t, "0.00") & " seconds"
End Sub

Sub EarlyVsLateBinding()
    ' Early binding: Dim dict As Scripting.Dictionary (needs reference,
    ' IntelliSense, faster, version risk)
    ' Late binding: Dim dict As Object: Set dict = CreateObject(...)
    ' (no reference, portable, no IntelliSense) <- used in this package
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "A", 1
    Debug.Print dict("A")
End Sub

Sub SendOutlookEmail()
    ' Late binding Outlook. Review before sending in real use.
    Dim olApp As Object, olMail As Object
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    Set olMail = olApp.CreateItem(0)   ' 0 = mail item
    With olMail
        .To = "client@example.com"
        .Subject = "Exposure Summary Report"
        .Body = "Hello," & vbCrLf & vbCrLf & "Please find attached the summary." & _
                vbCrLf & vbCrLf & "Regards," & vbCrLf & "Amit Dey"
        .Attachments.Add ThisWorkbook.FullName
        .Display   ' show first; use .Send only when sure
    End With
End Sub

Sub ScheduleMacro()
    ' Run macro after 10 seconds / at fixed time
    Application.OnTime Now + TimeValue("00:00:10"), "HelloWorld"
    ' Application.OnTime TimeValue("09:00:00"), "DailyReport"
End Sub

'--- EVENTS: put event code in ThisWorkbook / Sheet module, not here ---
' ThisWorkbook: Workbook_Open, Workbook_BeforeSave, Workbook_BeforeClose
' Sheet1: Worksheet_Change(ByVal Target As Range), Worksheet_SelectionChange
' Example (paste in Sheet module):
' Private Sub Worksheet_Change(ByVal Target As Range)
'     If Not Intersect(Target, Range("A2:A100")) Is Nothing Then
'         Application.EnableEvents = False
'         Target.Offset(0, 1).Value = Now
'         Application.EnableEvents = True
'     End If
' End Sub
