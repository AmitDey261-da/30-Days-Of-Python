Attribute VB_Name = "mod05_Strings_Dates"
Option Explicit
'====================================================================
' 05_Strings_Dates_Math - text cleaning, dates, maths, conversion
'====================================================================

Sub StringFunctions()
    Dim s As String: s = "  Amit Dey, Mumbai  "
    Debug.Print Trim(s)                    ' remove outer spaces
    Debug.Print UCase(Trim(s)), LCase(Trim(s))
    Debug.Print Len(Trim(s))
    Debug.Print Left("Mumbai", 3), Right("Mumbai", 3), Mid("Mumbai", 2, 3)
    Debug.Print InStr(1, s, "Dey")         ' position, 0 if not found
    Debug.Print Replace(s, "Mumbai", "Pune")
    Debug.Print StrReverse("ABC")
    Debug.Print String(5, "*")             ' *****
    Debug.Print Format(1234567.89, "#,##0.00")
    Debug.Print Format(0.856, "0.0%")
    Debug.Print Format(Date, "dd-mmm-yyyy")
    ' Clean messy text: remove extra spaces inside
    Debug.Print Application.WorksheetFunction.Trim("Amit    Dey")
End Sub

Sub SplitJoinDemo()
    Dim parts As Variant
    parts = Split("FL|TX|LA|CA", "|")
    Dim i As Long
    For i = LBound(parts) To UBound(parts)
        Debug.Print i, parts(i)
    Next i
    Debug.Print Join(parts, ", ")
End Sub

Sub DateFunctions()
    Debug.Print Date, Now, Time
    Debug.Print Year(Date), Month(Date), Day(Date)
    Debug.Print Weekday(Date), WeekdayName(Weekday(Date))
    Debug.Print DateAdd("m", 1, Date)          ' +1 month; "d" days "yyyy" years
    Debug.Print DateDiff("d", Date, Date + 30) ' difference in days
    Debug.Print DateSerial(2026, 12, 29)
    Debug.Print EOMonthDemo(Date)
    Debug.Print IsDate("29-Dec-2026")
End Sub

Function EOMonthDemo(dt As Date) As Date
    EOMonthDemo = DateSerial(Year(dt), Month(dt) + 1, 0) ' last day of month
End Function

Sub MathFunctions()
    Debug.Print Abs(-50), Sqr(144), Int(9.9), Fix(-9.9)
    Debug.Print Round(2.567, 2)
    Debug.Print Application.WorksheetFunction.RoundUp(2.11, 0)
    Debug.Print Rnd                            ' random 0..1; Randomize first
    Randomize
    Debug.Print Int(Rnd * 100) + 1             ' random 1..100
    Debug.Print Log(100), Exp(1), Sin(0), Cos(0)
    ' Worksheet functions from VBA:
    Debug.Print Application.WorksheetFunction.Sum(Range("A1:A10"))
    Debug.Print Application.WorksheetFunction.Average(Range("A1:A10"))
    Debug.Print Application.WorksheetFunction.VLookup("FL", Range("A:B"), 2, False)
End Sub

Sub ConversionAndCheck()
    Debug.Print CInt("42"), CDbl("3.14"), CStr(123), CBool(1), CDate("2026-12-29")
    Debug.Print Val("123abc")        ' 123, stops at letter
    Debug.Print IsNumeric("123"), IsEmpty(Range("Z1")), IsArray(Array(1, 2))
    Debug.Print TypeName(123), VarType("text")
    ' Safe number from cell:
    Dim v As Variant: v = Range("A1").Value
    If IsNumeric(v) Then Debug.Print CDbl(v) Else Debug.Print "Not a number"
End Sub
