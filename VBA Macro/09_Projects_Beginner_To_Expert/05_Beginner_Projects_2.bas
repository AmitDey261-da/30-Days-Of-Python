Attribute VB_Name = "modProjectsBeginner2"
Option Explicit

' ============================================================
' VBA Projects Batch 2 - Beginner (P101-P125)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P101: Leap Year Checker
' LEVEL: Beginner
' WHAT: Checks if a year is a leap year.
' WHY: Date logic is used in billing, interest and policy periods.
' HOW: Apply rule: divisible by 400, or by 4 and not by 100.
' ------------------------------------------------------------
Public Sub P101_Leap_Year_Checker()
    Dim yr As Long, ws As Worksheet: yr = 2028 ' Change this year and run again
    Set ws = DemoSheet("P101_LeapYear") ' Get a clean demo sheet
    ' Leap rule has 3 parts; brackets make the logic clear
    Dim isLeap As Boolean
    isLeap = (yr Mod 400 = 0) Or ((yr Mod 4 = 0) And (yr Mod 100 <> 0))
    ws.Range("A1").Value = "Year": ws.Range("B1").Value = yr
    ws.Range("A2").Value = "Leap year?": ws.Range("B2").Value = IIf(isLeap, "YES - Feb has 29 days", "NO - Feb has 28 days")
    MsgBox yr & " leap year? " & isLeap, vbInformation, "P101" ' Show result quickly
End Sub

' ------------------------------------------------------------
' PROJECT P102: Prime Number Checker
' LEVEL: Beginner
' WHAT: Checks if a number is prime.
' WHY: Teaches loops, Mod and early exit; used in interview tests.
' HOW: Test divisors from 2 to square root; stop at first divisor.
' ------------------------------------------------------------
Public Sub P102_Prime_Number_Checker()
    Dim n As Long, i As Long, isPrime As Boolean: n = 97: isPrime = (n > 1)
    ' Only test up to Sqr(n): if a factor exists, one factor is <= square root
    For i = 2 To Int(Sqr(n))
        If n Mod i = 0 Then isPrime = False: Exit For ' Found divisor, no need to continue
    Next i
    MsgBox n & " is prime? " & isPrime, vbInformation, "P102"
End Sub

' ------------------------------------------------------------
' PROJECT P103: Factorial Calculator
' LEVEL: Beginner
' WHAT: Calculates n! = 1 x 2 x ... x n.
' WHY: Foundation for probability and combinatorics in risk work.
' HOW: Multiply numbers in a loop; use Double because factorial grows fast.
' ------------------------------------------------------------
Public Sub P103_Factorial_Calculator()
    Dim n As Long, i As Long, result As Double: n = 10: result = 1
    For i = 2 To n: result = result * i: Next i ' Each step multiplies running total
    MsgBox n & "! = " & Format(result, "#,##0"), vbInformation, "P103"
End Sub

' ------------------------------------------------------------
' PROJECT P104: Fibonacci Series
' LEVEL: Beginner
' WHAT: Prints first 15 Fibonacci numbers.
' WHY: Teaches updating two variables; series appears in growth patterns.
' HOW: Each next number = previous two added; shift variables forward.
' ------------------------------------------------------------
Public Sub P104_Fibonacci_Series()
    Dim ws As Worksheet, a As Long, b As Long, c As Long, i As Long
    Set ws = DemoSheet("P104_Fibonacci"): a = 0: b = 1
    ws.Range("A1").Value = "Position": ws.Range("B1").Value = "Value"
    For i = 1 To 15
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = a ' Write current value
        c = a + b: a = b: b = c ' Shift: old b becomes new a
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P105: Palindrome Checker
' LEVEL: Beginner
' WHAT: Checks if text reads same forward and backward.
' WHY: String reversal is a common interview and data-cleaning task.
' HOW: Remove spaces, lower case, compare with reversed text.
' ------------------------------------------------------------
Public Sub P105_Palindrome_Checker()
    Dim s As String, t As String, rev As String, i As Long
    s = "Never odd or even": t = LCase(Replace(s, " ", "")) ' Normalise before comparing
    For i = Len(t) To 1 Step -1: rev = rev & Mid(t, i, 1): Next i ' Build reversed string
    MsgBox s & vbCrLf & "Palindrome? " & (t = rev), vbInformation, "P105"
End Sub

' ------------------------------------------------------------
' PROJECT P106: Vowel And Consonant Counter
' LEVEL: Beginner
' WHAT: Counts vowels and consonants in text.
' WHY: Text analysis basics for names and comments cleaning.
' HOW: Loop each character and test with InStr against vowel list.
' ------------------------------------------------------------
Public Sub P106_Vowel_And_Consonant_Counter()
    Dim s As String, i As Long, ch As String, v As Long, c As Long
    s = LCase("Catastrophe Modelling"): 
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "a" And ch <= "z" Then ' Only count letters, ignore spaces
            If InStr("aeiou", ch) > 0 Then v = v + 1 Else c = c + 1
        End If
    Next i
    MsgBox "Vowels=" & v & " Consonants=" & c, vbInformation, "P106"
End Sub

' ------------------------------------------------------------
' PROJECT P107: Unit Converters
' LEVEL: Beginner
' WHAT: Converts km/miles, kg/pounds, litres/gallons.
' WHY: Daily office conversions for exposure data from US clients.
' HOW: Multiply by fixed conversion factor; show table on sheet.
' ------------------------------------------------------------
Public Sub P107_Unit_Converters()
    Dim ws As Worksheet: Set ws = DemoSheet("P107_Units")
    ws.Range("A1:C1").Value = Array("Input", "Conversion", "Result") ' Header row in one line
    ws.Range("A2").Value = 100: ws.Range("B2").Value = "km to miles": ws.Range("C2").Value = 100 * 0.621371
    ws.Range("A3").Value = 70: ws.Range("B3").Value = "kg to pounds": ws.Range("C3").Value = 70 * 2.20462
    ws.Range("A4").Value = 50: ws.Range("B4").Value = "litres to gallons": ws.Range("C4").Value = 50 * 0.264172
    ws.Columns("A:C").AutoFit ' Make columns readable
End Sub

' ------------------------------------------------------------
' PROJECT P108: Tip And Bill Splitter
' LEVEL: Beginner
' WHAT: Splits restaurant bill plus tip between people.
' WHY: Simple percentage maths used everywhere in finance.
' HOW: Tip = bill x percent; per person = total / people.
' ------------------------------------------------------------
Public Sub P108_Tip_And_Bill_Splitter()
    Dim bill As Double, tipPct As Double, people As Long
    bill = 2400: tipPct = 0.1: people = 4
    Dim total As Double: total = bill * (1 + tipPct) ' Add tip to bill
    MsgBox "Total Rs " & Format(total, "#,##0") & vbCrLf & "Per person Rs " & Format(total / people, "#,##0"), vbInformation, "P108"
End Sub

' ------------------------------------------------------------
' PROJECT P109: Discount Calculator
' LEVEL: Beginner
' WHAT: Applies slab discount based on purchase amount.
' WHY: Pricing logic like insurance premium discounts.
' HOW: Select Case picks discount percent by amount slab.
' ------------------------------------------------------------
Public Sub P109_Discount_Calculator()
    Dim amt As Double, pct As Double: amt = 75000
    Select Case amt ' Cleaner than many If ElseIf for slabs
        Case Is >= 100000: pct = 0.2
        Case Is >= 50000: pct = 0.15
        Case Is >= 10000: pct = 0.1
        Case Else: pct = 0.05
    End Select
    MsgBox "Amount " & amt & " Discount " & Format(pct, "0%") & " Pay " & Format(amt * (1 - pct), "#,##0"), vbInformation, "P109"
End Sub

' ------------------------------------------------------------
' PROJECT P110: Marks Percentage And Division
' LEVEL: Beginner
' WHAT: Calculates percentage and division from 5 subjects.
' WHY: Result processing is classic Excel automation.
' HOW: Sum marks, divide by maximum, grade by percentage bands.
' ------------------------------------------------------------
Public Sub P110_Marks_Percentage_And_Division()
    Dim ws As Worksheet, marks As Variant, i As Long, total As Double
    Set ws = DemoSheet("P110_Marks"): marks = Array(82, 76, 91, 68, 88)
    For i = LBound(marks) To UBound(marks): total = total + marks(i): Next i
    Dim pct As Double: pct = total / 500 * 100
    ws.Range("A1").Value = "Total": ws.Range("B1").Value = total
    ws.Range("A2").Value = "Percentage": ws.Range("B2").Value = Format(pct, "0.0") & "%"
    ws.Range("A3").Value = "Division": ws.Range("B3").Value = IIf(pct >= 60, "First", IIf(pct >= 45, "Second", "Third"))
End Sub

' ------------------------------------------------------------
' PROJECT P111: Multiplication Table
' LEVEL: Beginner
' WHAT: Writes multiplication table of a number.
' WHY: Nested value generation; formatting practice.
' HOW: Loop 1 to 10 and write n x i = result.
' ------------------------------------------------------------
Public Sub P111_Multiplication_Table()
    Dim ws As Worksheet, n As Long, i As Long
    Set ws = DemoSheet("P111_Table"): n = 17
    For i = 1 To 10
        ws.Cells(i, 1).Value = n & " x " & i ' Left side text
        ws.Cells(i, 2).Value = n * i ' Right side answer
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P112: Star Pattern Printer
' LEVEL: Beginner
' WHAT: Prints triangle star pattern in cells.
' WHY: Loop control practice for interviews.
' HOW: Outer loop = rows, inner loop = stars per row.
' ------------------------------------------------------------
Public Sub P112_Star_Pattern_Printer()
    Dim ws As Worksheet, r As Long, c As Long, line As String
    Set ws = DemoSheet("P112_Stars")
    For r = 1 To 8
        line = "" ' Reset line for every row
        For c = 1 To r: line = line & "* ": Next c ' Stars equal row number
        ws.Cells(r, 1).Value = line
    Next r
End Sub

' ------------------------------------------------------------
' PROJECT P113: Reverse String And Words
' LEVEL: Beginner
' WHAT: Reverses a string and reverses word order.
' WHY: Text manipulation for names and codes.
' HOW: Character loop for string; Split + reverse loop for words.
' ------------------------------------------------------------
Public Sub P113_Reverse_String_And_Words()
    Dim s As String, rev As String, i As Long, words As Variant, revWords As String
    s = "Amit Dey Mumbai"
    For i = Len(s) To 1 Step -1: rev = rev & Mid(s, i, 1): Next i
    words = Split(s, " ") ' Split makes array of words
    For i = UBound(words) To LBound(words) Step -1: revWords = revWords & words(i) & " ": Next i
    MsgBox "Reversed: " & rev & vbCrLf & "Words reversed: " & Trim(revWords), vbInformation, "P113"
End Sub

' ------------------------------------------------------------
' PROJECT P114: Word Frequency Simple
' LEVEL: Beginner
' WHAT: Counts how many times each word appears.
' WHY: Base for text mining and log analysis.
' HOW: Split text, Dictionary counts each word.
' ------------------------------------------------------------
Public Sub P114_Word_Frequency_Simple()
    Dim dict As Object, words As Variant, i As Long, k As Variant, ws As Worksheet
    Set dict = CreateObject("Scripting.Dictionary") ' Late binding, no reference needed
    words = Split(LCase("data quality data model data risk model"), " ")
    For i = LBound(words) To UBound(words)
        dict(words(i)) = dict(words(i)) + 1 ' Missing key starts at 0 in VBA Dictionary
    Next i
    Set ws = DemoSheet("P114_WordFreq"): ws.Range("A1:B1").Value = Array("Word", "Count")
    i = 2: For Each k In dict.Keys: ws.Cells(i, 1).Value = k: ws.Cells(i, 2).Value = dict(k): i = i + 1: Next k
End Sub

' ------------------------------------------------------------
' PROJECT P115: Max Min Average Finder
' LEVEL: Beginner
' WHAT: Finds max, min, average, second max from list.
' WHY: Summary statistics for any numeric column.
' HOW: One loop tracks max/min/sum; second max updates carefully.
' ------------------------------------------------------------
Public Sub P115_Max_Min_Average_Finder()
    Dim arr As Variant, i As Long, mx As Double, mn As Double, second As Double, total As Double
    arr = Array(45, 92, 67, 92, 38, 77): mx = arr(0): mn = arr(0): second = -1E+30
    For i = LBound(arr) To UBound(arr)
        total = total + arr(i)
        If arr(i) > mx Then second = mx: mx = arr(i) ElseIf arr(i) > second And arr(i) < mx Then second = arr(i)
        If arr(i) < mn Then mn = arr(i)
    Next i
    MsgBox "Max=" & mx & " Second=" & second & " Min=" & mn & " Avg=" & Format(total / 6, "0.0"), vbInformation, "P115"
End Sub

' ------------------------------------------------------------
' PROJECT P116: Odd Even Sorter
' LEVEL: Beginner
' WHAT: Separates numbers into odd and even lists.
' WHY: Filtering logic used in data segregation.
' HOW: Mod 2 = 0 means even; write to two columns.
' ------------------------------------------------------------
Public Sub P116_Odd_Even_Sorter()
    Dim ws As Worksheet, i As Long, rOdd As Long, rEven As Long
    Set ws = DemoSheet("P116_OddEven"): ws.Range("A1:B1").Value = Array("Odd", "Even")
    rOdd = 2: rEven = 2
    For i = 1 To 20
        If i Mod 2 = 0 Then ws.Cells(rEven, 2).Value = i: rEven = rEven + 1 Else ws.Cells(rOdd, 1).Value = i: rOdd = rOdd + 1
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P117: Alphabet Frequency
' LEVEL: Beginner
' WHAT: Counts each letter A-Z in text.
' WHY: Character analysis and Caesar cipher foundation.
' HOW: Array of 26 counters; Asc gives letter position.
' ------------------------------------------------------------
Public Sub P117_Alphabet_Frequency()
    Dim s As String, counts(1 To 26) As Long, i As Long, ch As String, ws As Worksheet
    s = UCase("Gallagher Re Mumbai")
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "A" And ch <= "Z" Then counts(Asc(ch) - 64) = counts(Asc(ch) - 64) + 1 ' A=65 so A->1
    Next i
    Set ws = DemoSheet("P117_AlphaFreq")
    For i = 1 To 26: ws.Cells(i, 1).Value = Chr(i + 64): ws.Cells(i, 2).Value = counts(i): Next i
End Sub

' ------------------------------------------------------------
' PROJECT P118: Date Adder
' LEVEL: Beginner
' WHAT: Adds days/months/years to a date.
' WHY: Policy expiry and due-date calculation.
' HOW: DateAdd with interval codes d, m, yyyy.
' ------------------------------------------------------------
Public Sub P118_Date_Adder()
    Dim d As Date: d = Date ' Today
    MsgBox "Today " & Format(d, "dd-mmm-yyyy") & vbCrLf & _
     "+30 days " & Format(DateAdd("d", 30, d), "dd-mmm-yyyy") & vbCrLf & _
     "+6 months " & Format(DateAdd("m", 6, d), "dd-mmm-yyyy") & vbCrLf & _
     "+1 year " & Format(DateAdd("yyyy", 1, d), "dd-mmm-yyyy"), vbInformation, "P118"
End Sub

' ------------------------------------------------------------
' PROJECT P119: Working Days Calculator
' LEVEL: Beginner
' WHAT: Counts working days between two dates.
' WHY: SLA and turnaround-time reporting.
' HOW: Loop each day; Weekday 2-6 means Mon-Fri.
' ------------------------------------------------------------
Public Sub P119_Working_Days_Calculator()
    Dim d1 As Date, d2 As Date, d As Date, cnt As Long
    d1 = Date: d2 = Date + 30
    For d = d1 To d2
        If Weekday(d, vbMonday) <= 5 Then cnt = cnt + 1 ' vbMonday makes Mon=1..Sun=7
    Next d
    MsgBox "Working days in next 30 days: " & cnt, vbInformation, "P119"
End Sub

' ------------------------------------------------------------
' PROJECT P120: Countdown To Event
' LEVEL: Beginner
' WHAT: Days/hours left until a target date.
' WHY: Deadline reminders for bills and exams.
' HOW: Subtract Now from target; split into days and hours.
' ------------------------------------------------------------
Public Sub P120_Countdown_To_Event()
    Dim target As Date, diff As Double
    target = DateSerial(Year(Date) + 1, 1, 1) ' Next New Year
    diff = target - Now ' Difference is in days as decimal
    MsgBox "Days left: " & Int(diff) & " Hours part: " & Format((diff - Int(diff)) * 24, "0"), vbInformation, "P120"
End Sub

' ------------------------------------------------------------
' PROJECT P121: Simple Interest Calculator
' LEVEL: Beginner
' WHAT: SI = P x R x T / 100.
' WHY: Banking basics every analyst must know.
' HOW: Direct formula; show total amount also.
' ------------------------------------------------------------
Public Sub P121_Simple_Interest_Calculator()
    Dim p As Double, r As Double, t As Double, si As Double
    p = 500000: r = 8.5: t = 3: si = p * r * t / 100
    MsgBox "Principal " & Format(p, "#,##0") & vbCrLf & "Simple Interest " & Format(si, "#,##0") & _
     vbCrLf & "Total " & Format(p + si, "#,##0"), vbInformation, "P121"
End Sub

' ------------------------------------------------------------
' PROJECT P122: Compound Interest Calculator
' LEVEL: Beginner
' WHAT: Year-wise compound growth table.
' WHY: Investment and loan growth understanding.
' HOW: Each year balance = balance x (1+rate).
' ------------------------------------------------------------
Public Sub P122_Compound_Interest_Calculator()
    Dim ws As Worksheet, bal As Double, yr As Long
    Set ws = DemoSheet("P122_Compound"): bal = 100000
    ws.Range("A1:B1").Value = Array("Year", "Balance")
    For yr = 1 To 10
        bal = bal * 1.1 ' 10 percent growth every year
        ws.Cells(yr + 1, 1).Value = yr: ws.Cells(yr + 1, 2).Value = Round(bal, 0)
    Next yr
End Sub

' ------------------------------------------------------------
' PROJECT P123: Area And Volume Calculators
' LEVEL: Beginner
' WHAT: Area of circle/rectangle/triangle, volume of box.
' WHY: Geometry for exposure and engineering background.
' HOW: Use Pi constant via WorksheetFunction.Pi or 3.14159.
' ------------------------------------------------------------
Public Sub P123_Area_And_Volume_Calculators()
    Dim pi As Double: pi = WorksheetFunction.Pi() ' Accurate Pi from Excel
    MsgBox "Circle r=7 area=" & Format(pi * 7 ^ 2, "0.0") & vbCrLf & _
     "Rectangle 10x5=" & 10 * 5 & vbCrLf & "Triangle b=10 h=6=" & 0.5 * 10 * 6 & _
     vbCrLf & "Box volume 2x3x4=" & 2 * 3 * 4, vbInformation, "P123"
End Sub

' ------------------------------------------------------------
' PROJECT P124: Number To Words Simple
' LEVEL: Beginner
' WHAT: Converts number up to 999 into English words.
' WHY: Cheque/invoice amount in words is real office need.
' HOW: Split hundreds/tens/ones and join word arrays.
' ------------------------------------------------------------
Public Sub P124_Number_To_Words_Simple()
    Dim n As Long: n = 786
    MsgBox n & " = " & NumWords999(n), vbInformation, "P124" ' Helper function below in this module
End Sub

' ------------------------------------------------------------
' PROJECT P125: Guess The Number Game
' LEVEL: Beginner
' WHAT: Computer picks number, user guesses with hints.
' WHY: InputBox + loop + Randomize practice.
' HOW: Rnd picks 1-50; loop until correct, count attempts.
' ------------------------------------------------------------
Public Sub P125_Guess_The_Number_Game()
    Dim secret As Long, guess As Long, tries As Long, answer As String
    Randomize ' Seed random generator with timer so sequence changes
    secret = Int(Rnd * 50) + 1
    Do
        answer = InputBox("Guess 1-50 (Cancel to stop)", "P125")
        If answer = "" Then Exit Do ' Cancel pressed
        guess = Val(answer): tries = tries + 1
        If guess < secret Then MsgBox "Too low" ElseIf guess > secret Then MsgBox "Too high"
    Loop While guess <> secret
    If guess = secret Then MsgBox "Correct in " & tries & " tries!", vbInformation, "P125"
End Sub

Private Function DemoSheet(ByVal sheetName As String) As Worksheet
    ' WHAT: returns a clean sheet with given name, creating it if needed.
    ' WHY: every project gets its own demo sheet, old output cleared.
    On Error Resume Next
    Set DemoSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If DemoSheet Is Nothing Then
        Set DemoSheet = ThisWorkbook.Worksheets.Add
        DemoSheet.Name = sheetName
    End If
    DemoSheet.Cells.Clear
    DemoSheet.Activate
End Function

Private Function NumWords999(ByVal n As Long) As String
    ' Helper for P124: converts 0-999 to words.
    Dim ones As Variant, tens As Variant
    ones = Array("", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", _
                 "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen")
    tens = Array("", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety")
    If n = 0 Then NumWords999 = "Zero": Exit Function
    If n >= 100 Then NumWords999 = ones(n \ 100) & " Hundred ": n = n Mod 100
    If n >= 20 Then NumWords999 = NumWords999 & tens(n \ 10) & " ": n = n Mod 10
    If n > 0 Then NumWords999 = NumWords999 & ones(n)
    NumWords999 = Trim(NumWords999)
End Function
