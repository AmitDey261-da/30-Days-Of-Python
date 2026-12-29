Attribute VB_Name = "mod04_Arrays"
Option Explicit
'====================================================================
' 04_Arrays_Collections_Dictionary
' Arrays = fast in-memory tables. Dictionary = key->value lookup.
' Collection = ordered list of items/objects.
'====================================================================

Sub ArrayBasics()
    Dim arrCities(1 To 3) As String
    arrCities(1) = "Mumbai": arrCities(2) = "Delhi": arrCities(3) = "Pune"
    Dim i As Long
    For i = LBound(arrCities) To UBound(arrCities)
        Debug.Print i, arrCities(i)
    Next i
    Dim arrNums As Variant
    arrNums = Array(10, 20, 30, 40)      ' 0-based by default
    Debug.Print "Count", UBound(arrNums) - LBound(arrNums) + 1
    ' Dynamic array + ReDim Preserve (Preserve keeps old values, last dim only)
    Dim arrDyn() As String, n As Long
    For n = 1 To 5
        ReDim Preserve arrDyn(1 To n)
        arrDyn(n) = "Item " & n
    Next n
    Debug.Print Join(arrDyn, ", ")
    Debug.Print Join(Split("FL,TX,LA", ","), " | ")
End Sub

Sub RangeToArrayFast()
    ' PROFESSIONAL SPEED SECRET: read whole range into array, process in
    ' memory, write back once. 100x faster than cell-by-cell.
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim arrData As Variant
    arrData = ws.Range("A2:C1000").Value   ' 2D array, 1-based rows/cols
    Dim r As Long, dblTotal As Double
    For r = 1 To UBound(arrData, 1)
        If IsNumeric(arrData(r, 3)) Then dblTotal = dblTotal + arrData(r, 3)
    Next r
    MsgBox "Total col C = " & Format(dblTotal, "#,##0")
    ' Write array back to sheet in one line:
    ' ws.Range("E2").Resize(UBound(arrData,1), UBound(arrData,2)).Value = arrData
End Sub

Sub DictionaryDemo()
    ' Late binding: no reference needed. Early: Microsoft Scripting Runtime.
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare     ' case-insensitive keys
    dict.Add "FL", 1250000
    dict.Add "TX", 980000
    dict("CA") = 760000                   ' add or update
    If dict.Exists("FL") Then Debug.Print "FL TIV", dict("FL")
    Dim k As Variant
    For Each k In dict.Keys
        Debug.Print k, dict(k)
    Next k
    dict.Remove "TX"
    Debug.Print "Count", dict.Count
End Sub

Sub DictionaryGroupSum()
    ' Group-by sum like pivot/SQL GROUP BY. State in col A, TIV in col B.
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim lngLast As Long: lngLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim arrData As Variant: arrData = ws.Range("A2:B" & lngLast).Value
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim r As Long, strKey As String
    For r = 1 To UBound(arrData, 1)
        strKey = CStr(arrData(r, 1))
        dict(strKey) = dict(strKey) + Val(arrData(r, 2))
    Next r
    Dim k As Variant, lngOut As Long: lngOut = 2
    ws.Range("D1:E1").Value = Array("State", "Total TIV")
    For Each k In dict.Keys
        ws.Cells(lngOut, 4).Value = k
        ws.Cells(lngOut, 5).Value = dict(k)
        lngOut = lngOut + 1
    Next k
End Sub

Sub CollectionDemo()
    Dim col As New Collection
    col.Add "Mumbai", "city1"
    col.Add "Delhi", "city2"
    col.Add 87000
    Debug.Print col(1), col("city2"), col.Count
    col.Remove 1
    Dim item As Variant
    For Each item In col
        Debug.Print item
    Next item
End Sub

Sub SortArrayDemo()
    ' Bubble sort small array (for big data use sheet Sort or ArrayList)
    Dim arr As Variant: arr = Array(50, 10, 40, 20, 30)
    Dim i As Long, j As Long, tmp As Variant
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) < arr(i) Then tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
        Next j
    Next i
    Debug.Print Join(arr, ",")
    ' .NET ArrayList sort (late binding, Windows)
    Dim al As Object: Set al = CreateObject("System.Collections.ArrayList")
    al.Add 50: al.Add 10: al.Add 40: al.Sort
    Debug.Print al(0), al(1), al(2)
End Sub
