Attribute VB_Name = "modSQLServer"
Option Explicit
'====================================================================
' modSQLServer - ADODB SQL Server: SELECT, parameters, stored proc,
' INSERT/UPDATE/DELETE, transactions, bulk CSV import
' Replace YOUR_SERVER / YOUR_DATABASE in your own copy.
' Prefer Windows Authentication. Never hard-code real passwords.
'====================================================================

Private Const CONN_STR As String = _
    "Provider=SQLOLEDB;Data Source=YOUR_SERVER;" & _
    "Initial Catalog=YOUR_DATABASE;Integrated Security=SSPI;"

Function OpenConnection() As Object
    Dim conn As Object: Set conn = CreateObject("ADODB.Connection")
    conn.ConnectionTimeout = 30
    conn.CommandTimeout = 120
    conn.Open CONN_STR
    Set OpenConnection = conn
End Function

Sub SelectToSheet()
    On Error GoTo ErrHandler
    Dim conn As Object, rs As Object
    Set conn = OpenConnection()
    Set rs = CreateObject("ADODB.Recordset")
    Dim strSql As String
    strSql = "SELECT State, COUNT(*) AS Locations, SUM(TIV) AS TotalTIV, " & _
             "SUM(Premium) AS Premium, SUM(Loss) AS Loss " & _
             "FROM dbo.Exposure GROUP BY State ORDER BY TotalTIV DESC"
    rs.Open strSql, conn, 3, 1   ' adOpenStatic, adLockReadOnly
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("SQL_Result")
    ws.Cells.Clear
    ' Headers
    Dim c As Long
    For c = 0 To rs.Fields.Count - 1
        ws.Cells(1, c + 1).Value = rs.Fields(c).Name
        ws.Cells(1, c + 1).Font.Bold = True
    Next c
    ws.Range("A2").CopyFromRecordset rs   ' all rows, one line, fast
    ws.Columns.AutoFit
    rs.Close: conn.Close
    MsgBox "SQL data loaded.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "SQL Error " & Err.Number & ": " & Err.Description, vbCritical
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = 1 Then rs.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
End Sub

Sub ParameterQuery()
    ' Safe parameter query - prevents SQL injection
    Dim conn As Object, cmd As Object, rs As Object
    Set conn = OpenConnection()
    Set cmd = CreateObject("ADODB.Command")
    With cmd
        .ActiveConnection = conn
        .CommandText = "SELECT * FROM dbo.Exposure WHERE State = ? AND TIV > ?"
        .CommandType = 1  ' adCmdText
        .Parameters.Append .CreateParameter("State", 200, 1, 2, "FL")     ' adVarChar
        .Parameters.Append .CreateParameter("MinTIV", 5, 1, , 1000000)   ' adDouble
    End With
    Set rs = cmd.Execute
    Do While Not rs.EOF
        Debug.Print rs.Fields("ID").Value, rs.Fields("State").Value, rs.Fields("TIV").Value
        rs.MoveNext
    Loop
    rs.Close: conn.Close
End Sub

Sub StoredProcedureExample()
    Dim conn As Object, cmd As Object, rs As Object
    Set conn = OpenConnection()
    Set cmd = CreateObject("ADODB.Command")
    With cmd
        .ActiveConnection = conn
        .CommandText = "dbo.usp_ExposureSummaryByState"
        .CommandType = 4  ' adCmdStoredProc
        .Parameters.Append .CreateParameter("State", 200, 1, 2, "FL")
    End With
    Set rs = cmd.Execute
    ThisWorkbook.Worksheets("SQL_Result").Range("A2").CopyFromRecordset rs
    rs.Close: conn.Close
End Sub

Sub InsertUpdateDelete()
    Dim conn As Object: Set conn = OpenConnection()
    Dim cmd As Object: Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    ' INSERT with parameters
    cmd.CommandText = "INSERT INTO dbo.Exposure (ID, State, TIV, Premium) VALUES (?, ?, ?, ?)"
    cmd.Parameters.Append cmd.CreateParameter("ID", 200, 1, 20, "LOC999")
    cmd.Parameters.Append cmd.CreateParameter("State", 200, 1, 2, "FL")
    cmd.Parameters.Append cmd.CreateParameter("TIV", 5, 1, , 750000)
    cmd.Parameters.Append cmd.CreateParameter("Premium", 5, 1, , 22000)
    cmd.Execute
    ' UPDATE (always WHERE)
    conn.Execute "UPDATE dbo.Exposure SET Premium = Premium * 1.05 WHERE State = 'FL'"
    ' DELETE (always WHERE, test with SELECT first)
    ' conn.Execute "DELETE FROM dbo.Exposure WHERE ID = 'LOC999'"
    conn.Close
    MsgBox "Insert/Update done.", vbInformation
End Sub

Sub TransactionExample()
    Dim conn As Object: Set conn = OpenConnection()
    On Error GoTo RollbackHandler
    conn.BeginTrans
    conn.Execute "UPDATE dbo.Accounts SET Balance = Balance - 1000 WHERE ID = 1"
    conn.Execute "UPDATE dbo.Accounts SET Balance = Balance + 1000 WHERE ID = 2"
    conn.CommitTrans
    conn.Close
    MsgBox "Transaction committed.", vbInformation
    Exit Sub
RollbackHandler:
    conn.RollbackTrans
    conn.Close
    MsgBox "Rolled back: " & Err.Description, vbCritical
End Sub

Sub CreateTableAndBulkImportCsv()
    Dim conn As Object: Set conn = OpenConnection()
    On Error Resume Next
    conn.Execute "DROP TABLE dbo.ExposureImport"
    On Error GoTo 0
    conn.Execute "CREATE TABLE dbo.ExposureImport (" & _
        "ID VARCHAR(20), State VARCHAR(2), Occupancy VARCHAR(50), " & _
        "TIV FLOAT, Premium FLOAT, Loss FLOAT)"
    ' BULK INSERT needs file path on SQL Server machine + permission.
    ' For local CSV, loop rows with parameter INSERT instead (safer):
    Dim strPath As String
    strPath = Application.GetOpenFilename("CSV Files (*.csv),*.csv", , "Select CSV to import")
    If strPath = "False" Then conn.Close: Exit Sub
    Dim intFile As Integer: intFile = FreeFile
    Open strPath For Input As #intFile
    Dim strLine As String, arr As Variant, blnHeader As Boolean: blnHeader = True
    Dim cmd As Object: Set cmd = CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO dbo.ExposureImport VALUES (?, ?, ?, ?, ?, ?)"
    Dim p As Long
    For p = 1 To 6
        cmd.Parameters.Append cmd.CreateParameter("p" & p, 200, 1, 100)
    Next p
    conn.BeginTrans
    Do While Not EOF(intFile)
        Line Input #intFile, strLine
        If blnHeader Then blnHeader = False: GoTo NextLine
        arr = Split(strLine, ",")
        If UBound(arr) >= 5 Then
            For p = 0 To 5
                cmd.Parameters(p).Value = arr(p)
            Next p
            cmd.Execute
        End If
NextLine:
    Loop
    Close #intFile
    conn.CommitTrans
    conn.Close
    MsgBox "CSV imported to dbo.ExposureImport.", vbInformation
End Sub
