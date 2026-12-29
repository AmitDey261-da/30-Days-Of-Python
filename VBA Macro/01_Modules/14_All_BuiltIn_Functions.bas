Attribute VB_Name = "mod14_All_Functions"
Option Explicit
'====================================================================
' 14_All_BuiltIn_Functions - EVERY built-in function group, examples
' Run each Sub, watch Immediate Window (Ctrl+G)
'====================================================================

Sub StringFunctionsAll()
    Dim s As String: s = "Amit Dey, Mumbai"
    Debug.Print Len(s), Left(s, 4), Right(s, 6), Mid(s, 6, 3)
    Debug.Print InStr(s, "Dey"), InStrRev(s, "i")
    Debug.Print Replace(s, "Mumbai", "Pune")
    Debug.Print Trim("  x  "), LTrim("  x"), RTrim("x  ")
    Debug.Print UCase(s), LCase(s)
    Debug.Print StrComp("abc", "ABC", vbTextCompare)  ' 0 = equal
    Debug.Print StrConv("amit dey", vbProperCase)
    Debug.Print Join(Split("FL,TX,LA", ","), "|")
    Debug.Print Format(87000, "#,##0"), Format(Date, "dd-mmm-yyyy")
    Debug.Print Space(5) & "end", String(5, "*")
    Debug.Print Asc("A"), Chr(65), AscW("A"), ChrW(8377)  ' rupee sign
    Debug.Print StrReverse("ABC")
End Sub

Sub MathFunctionsAll()
    Debug.Print Abs(-9), Sgn(-9), Sgn(0), Sgn(9)
    Debug.Print Int(9.9), Int(-9.1), Fix(9.9), Fix(-9.1)
    Debug.Print Round(2.5), Round(3.5), Round(2.567, 2) ' bankers rounding!
    Debug.Print Sqr(144), Exp(1), Log(100)
    Debug.Print Sin(0), Cos(0), Tan(0), Atn(1)
    Randomize: Debug.Print Rnd, Int(Rnd * 100) + 1
End Sub

Sub ConversionFunctionsAll()
    Debug.Print CInt(3.6), CLng(123456), CSng(3.14), CDbl("2.5")
    Debug.Print CStr(123), CBool(1), CDate("2026-12-29")
    Debug.Print Val("123abc"), Str(123), Hex(255), Oct(8)
    Dim v As Variant: v = CVar(42): Debug.Print v, TypeName(v)
    Debug.Print IsError(CVErr(xlErrNA))
End Sub

Sub DateTimeFunctionsAll()
    Debug.Print Now, Date, Time, Timer
    Debug.Print DateAdd("d", 7, Date), DateAdd("m", 1, Date), DateAdd("yyyy", 1, Date)
    Debug.Print DateDiff("d", Date, Date + 30), DateDiff("m", Date, DateAdd("m", 3, Date))
    Debug.Print DatePart("q", Date), DatePart("ww", Date)
    Debug.Print DateSerial(2026, 12, 29), TimeSerial(10, 30, 0)
    Debug.Print Year(Date), Month(Date), Day(Date)
    Debug.Print Hour(Now), Minute(Now), Second(Now)
    Debug.Print Weekday(Date), WeekdayName(Weekday(Date)), MonthName(Month(Date))
    Debug.Print Format(Now, "yyyy-mm-dd hh:nn:ss")
End Sub

Sub ArrayInfoFunctionsAll()
    Dim arr As Variant: arr = Array(10, 20, 30)
    Debug.Print LBound(arr), UBound(arr), IsArray(arr)
    Debug.Print Join(Filter(Array("FL", "TX", "FLA"), "FL"), ",")
    Debug.Print IsNumeric("123"), IsDate("2026-12-29")
    Debug.Print IsEmpty(Empty), IsNull(Null), IsObject(ActiveSheet)
    Debug.Print VarType(123), VarType("text"), TypeName(123), TypeName(ActiveSheet)
End Sub

Sub FileFunctionsAll()
    Debug.Print CurDir, Dir(ThisWorkbook.Path & "\*.xlsm")
    Debug.Print FileLen(ThisWorkbook.FullName)
    Debug.Print FileDateTime(ThisWorkbook.FullName)
    ' MkDir "C:\Temp\NewFolder" : RmDir, Kill "file", Name "old" As "new"
    ' ChDir "C:\Temp" : ChDrive "C"
    ' Open/Close/Print/Write/Input/Line Input/EOF/LOF/Seek/Get/Put:
    ' see mod06 ReadWriteTextFile for full example.
    Dim intFile As Integer: intFile = FreeFile
    Debug.Print "Free file number:", intFile
End Sub

Sub InteractionFunctionsAll()
    Debug.Print MsgBox("Continue?", vbYesNo)
    Debug.Print InputBox("City:", "Input", "Mumbai")
    Beep
    Debug.Print Environ("USERNAME"), Environ("COMPUTERNAME")
    ' Shell "notepad.exe", vbNormalFocus
    ' SendKeys "^s"  ' Ctrl+S - avoid, unreliable; use object model
    ' AppActivate "Microsoft Excel"
End Sub

Sub FinancialFunctionsAll()
    ' Banking: PV present value, FV future, PMT payment, Rate, NPer,
    ' IPmt interest part, PPmt principal part, NPV, IRR
    Debug.Print "EMI PMT", -Pmt(0.09 / 12, 60, 1000000)
    Debug.Print "PV", PV(0.09 / 12, 60, -20833)
    Debug.Print "FV", FV(0.08 / 12, 120, -10000)
    Debug.Print "Rate monthly", Rate(60, -20833, 1000000)
    Debug.Print "NPer months", NPer(0.09 / 12, -20833, 1000000)
    Debug.Print "IPmt month1", IPmt(0.09 / 12, 1, 60, 1000000)
    Debug.Print "PPmt month1", PPmt(0.09 / 12, 1, 60, 1000000)
    Dim arrCF As Variant: arrCF = Array(10000, 12000, 15000)
    ' NPV/IRR need range/array of cash flows in Excel functions:
    Debug.Print "NPV", Application.WorksheetFunction.NPV(0.1, 10000, 12000, 15000)
End Sub

Sub ObjectFunctionsAll()
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "FL", 1
    Debug.Print CallByName(dict, "Count", VbGet)
    Dim xl As Object
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")  ' running Excel
    On Error GoTo 0
    Debug.Print "Excel running:", Not xl Is Nothing
    ' Err object: Err.Number, Err.Description, Err.Clear, Err.Raise
    ' Error(9) returns error text for code 9
    Debug.Print Error(9)
End Sub

Sub WorksheetFunctionsAll()
    ' Excel functions via WorksheetFunction + Evaluate
    With Application.WorksheetFunction
        Debug.Print .Sum(Range("A1:A10")), .Average(Range("A1:A10"))
        Debug.Print .CountIf(Range("A:A"), "FL")
        Debug.Print .SumIfs(Range("D:D"), Range("B:B"), "FL")
        Debug.Print .CountIfs(Range("B:B"), "FL", Range("D:D"), ">1000000")
        On Error Resume Next
        Debug.Print .VLookup("FL", Range("A:B"), 2, False)
        Debug.Print .Index(Range("B:B"), .Match("FL", Range("A:A"), 0))
        Debug.Print .XLookup("FL", Range("A:A"), Range("B:B")) ' newer Excel
        On Error GoTo 0
    End With
    Debug.Print Evaluate("SUM(A1:A10)")
    Debug.Print Evaluate("1+2*3")
End Sub
