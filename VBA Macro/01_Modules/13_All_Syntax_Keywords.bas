Attribute VB_Name = "mod13_All_Syntax"
Option Explicit
'====================================================================
' 13_All_Syntax_Keywords - EVERY VBA keyword/statement with example
' Keywords: Dim Const ReDim Preserve Static Public Private Friend
' If Then ElseIf Else End If, Select Case, For Next Step, For Each,
' Do While/Until Loop, While Wend, With End With, GoTo GoSub Return,
' On Error Resume Next/GoTo, Resume, Exit, Call, Let Set Get,
' Property, Type, Enum, Declare PtrSafe, Implements, Event RaiseEvent,
' New Nothing Empty Null Is Like Mod Not And Or Xor Eqv Imp AddressOf
'====================================================================

Public Const APP_NAME As String = "Exposure Tool"
Private mCounter As Long
Friend gSharedValue As String   ' Friend = visible in same project only

Public Enum RiskLevel
    RiskLow = 1
    RiskMedium = 2
    RiskHigh = 3
End Enum

Public Type ExposureRecordType   ' user-defined type (like struct)
    ID As String
    State As String
    TIV As Double
End Type

Public Event DataLoaded(ByVal lngRows As Long)  ' in class/form normally

Sub AllSyntaxDemo()
    Dim rec As ExposureRecordType
    rec.ID = "LOC001": rec.State = "FL": rec.TIV = 850000
    Dim lvl As RiskLevel: lvl = RiskHigh
    Debug.Print rec.ID, rec.State, rec.TIV, lvl

    ' With ... End With: avoid repeating object
    With ThisWorkbook.Worksheets(1).Range("A1")
        .Value = "Header": .Font.Bold = True
    End With

    ' While...Wend (old style, prefer Do While)
    Dim i As Long: i = 1
    While i <= 3
        Debug.Print "While", i: i = i + 1
    Wend

    ' Like pattern matching: * any chars, ? one char, # digit, [A-Z] set
    Debug.Print "FL" Like "[A-Z][A-Z]"        ' True
    Debug.Print "LOC001" Like "LOC###"        ' True
    Debug.Print "Mumbai" Like "Mum*"          ' True

    ' Is: compare objects. Nothing/Empty/Null:
    Dim obj As Object: Set obj = Nothing
    Debug.Print obj Is Nothing                ' True
    Dim vEmpty As Variant: Debug.Print IsEmpty(vEmpty)   ' True, never assigned
    Dim vNull As Variant: vNull = Null: Debug.Print IsNull(vNull) ' True, no valid data

    ' Logic operators
    Debug.Print True And False, True Or False, Not True
    Debug.Print True Xor False    ' True (different)
    Debug.Print True Eqv True     ' True (same)
    Debug.Print True Imp False    ' False (implication)

    ' Call + GoSub/Return (GoSub old style, prefer separate Sub)
    Call HelperSub("Amit")
    GoSub MyLabel
    Debug.Print "After GoSub"
    Exit Sub
MyLabel:
    Debug.Print "Inside GoSub"
    Return
End Sub

Sub HelperSub(strName As String)
    Debug.Print "Hello", strName
End Sub

Sub LetSetGetDemo()
    ' Let = value assignment (normal). Set = object assignment. Get = property read.
    Dim x As Long: Let x = 42          ' Let usually omitted: x = 42
    Dim ws As Worksheet: Set ws = ActiveSheet   ' Set required for objects
    Debug.Print x, ws.Name
End Sub

Sub ErrorSyntaxDemo()
    On Error GoTo ErrHandler
    Dim dbl As Double: dbl = 10 / 2
    Debug.Print dbl
    Exit Sub
ErrHandler:
    Debug.Print "Error", Err.Number, Err.Description
    Resume Next   ' continue after error line (use carefully)
End Sub

' Property in standard module is not typical; properties live in
' class/form modules. See clsExposureRecord.cls for Property Get/Let.
' Implements: class implements an interface class. Example:
'   In clsWorker: Implements IWorker
'   Private Sub IWorker_DoWork(): ... End Sub
' AddressOf: pass function pointer to API/timer callbacks:
'   Application.OnTime ... (no AddressOf) ; SetTimer API uses AddressOf TimerProc
' New: Dim col As New Collection / Dim rec As New clsExposureRecord
' Attribute VB_Name at top sets module name on import.
' Declare PtrSafe: see mod11_Advanced Windows API section.
