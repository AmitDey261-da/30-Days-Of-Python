Attribute VB_Name = "mod01_Basics"
Option Explicit
'====================================================================
' 01_Basics - Variables, data types, constants, operators,
'             MsgBox, InputBox, first macros
' Import: Alt+F11 > File > Import File > choose this .bas
' Run: cursor inside a Sub, press F5. Or Alt+F8.
'====================================================================

'--- CONSTANTS: fixed values, never change while running ---
Public Const COMPANY_NAME As String = "Gallagher Re"
Public Const MAX_ROWS As Long = 100000
Private Const TAX_RATE As Double = 0.18

Sub HelloWorld()
    MsgBox "Hello Amit! Welcome to VBA.", vbInformation, "First Macro"
End Sub

Sub VariablesAndTypes()
    ' Dim name As Type  -> declare variable. Always declare (Option Explicit).
    Dim strName As String: strName = "Amit Dey"          ' text
    Dim intAge As Integer: intAge = 29                   ' small whole number (-32768..32767)
    Dim lngPolicies As Long: lngPolicies = 150000        ' big whole number (use Long, not Integer)
    Dim dblPremium As Double: dblPremium = 125000.75     ' decimal number
    Dim curSalary As Currency: curSalary = 87000         ' money, 4 decimals, exact
    Dim blnActive As Boolean: blnActive = True           ' True / False
    Dim dtToday As Date: dtToday = Date                  ' date only; Now = date+time
    Dim varAnything As Variant: varAnything = "can hold anything" ' flexible, slower, use rarely
    Dim bytSmall As Byte: bytSmall = 255                 ' 0..255
    Dim sngRate As Single: sngRate = 3.14                ' small decimal (prefer Double)

    Debug.Print strName, intAge, lngPolicies, dblPremium
    Debug.Print curSalary, blnActive, dtToday, varAnything
    ' Debug.Print writes to Immediate Window: View > Immediate Window (Ctrl+G)
End Sub

Sub OperatorsDemo()
    Dim a As Double, b As Double
    a = 17: b = 5
    Debug.Print "Add", a + b            ' 22
    Debug.Print "Subtract", a - b       ' 12
    Debug.Print "Multiply", a * b       ' 85
    Debug.Print "Divide", a / b         ' 3.4
    Debug.Print "Integer divide", a \ b ' 3  (backslash)
    Debug.Print "Mod remainder", a Mod b ' 2
    Debug.Print "Power", a ^ 2          ' 289
    Debug.Print "Join text", "Loss" & " Ratio"  ' & joins strings
    ' Comparison: =  <>  <  >  <=  >=   returns True/False
    ' Logic: And, Or, Not, Xor
    Debug.Print (a > b) And (b > 0)     ' True
    Debug.Print Not (a = b)             ' True
End Sub

Sub MsgBoxDemo()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Do you want to continue?", vbYesNo + vbQuestion, "Confirm")
    If ans = vbYes Then
        MsgBox "You clicked Yes", vbInformation
    Else
        MsgBox "You clicked No", vbExclamation
    End If
    ' Buttons: vbOKOnly vbOKCancel vbYesNo vbYesNoCancel vbRetryCancel
    ' Icons: vbInformation vbExclamation vbCritical vbQuestion
End Sub

Sub InputBoxDemo()
    Dim strCity As String, dblAmount As Double
    strCity = InputBox("Enter your city:", "City", "Mumbai")
    If strCity = "" Then Exit Sub          ' user cancelled / empty
    dblAmount = Val(InputBox("Enter premium amount:", "Premium", "100000"))
    MsgBox "City: " & strCity & vbCrLf & "Premium: " & Format(dblAmount, "#,##0"), vbInformation
    ' Application.InputBox can force type: Type:=1 number, Type:=2 text, Type:=8 range
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox("Select a range:", Type:=8)
    On Error GoTo 0
    If Not rng Is Nothing Then MsgBox "You selected " & rng.Address
End Sub

Sub BankingExample_Interest()
    ' Simple interest = P * R * T / 100 ; compound = P*(1+R/100)^T - P
    Dim dblP As Double, dblR As Double, dblT As Double
    dblP = 100000: dblR = 8: dblT = 2
    Debug.Print "Simple interest", dblP * dblR * dblT / 100
    Debug.Print "Compound interest", dblP * (1 + dblR / 100) ^ dblT - dblP
    Debug.Print "Loss ratio %", Format(80 / 100, "0.0%")
End Sub

Sub ScopeDemo()
    ' Local variable: only inside this Sub. Module-level: top of module.
    ' Public variable/const: all modules. Static: remembers value between calls.
    Static lngCallCount As Long
    lngCallCount = lngCallCount + 1
    MsgBox "This macro ran " & lngCallCount & " time(s) in this session."
End Sub
