Attribute VB_Name = "mod06_Workbook_File"
Option Explicit
'====================================================================
' 06_Workbook_Worksheet_File - workbooks, sheets, files, folders
'====================================================================

Sub WorkbookBasics()
    Debug.Print ThisWorkbook.Name, ThisWorkbook.Path, ThisWorkbook.FullName
    Debug.Print ActiveWorkbook.Name, ActiveSheet.Name
    ' ThisWorkbook = file containing macro. ActiveWorkbook = file on screen.
    ' Professional code uses ThisWorkbook, not ActiveWorkbook.
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        Debug.Print wb.Name
    Next wb
End Sub

Sub WorksheetBasics()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Data")   ' error if missing -> handle
    ' Safe get-or-create sheet:
    Set ws = GetOrCreateSheet("Report")
    ws.Activate
    ws.Tab.Color = RGB(11, 61, 102)
    ws.Visible = xlSheetVisible   ' xlSheetHidden, xlSheetVeryHidden
    ' Copy / move / delete (delete asks confirm unless DisplayAlerts off)
    ' ws.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
End Sub

Function GetOrCreateSheet(strName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(strName)
    On Error GoTo 0
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateSheet.Name = strName
    End If
End Function

Sub OpenSaveCloseWorkbook()
    Dim wb As Workbook
    Set wb = Workbooks.Open("C:\Reports\Exposure.xlsx")
    ' ... work ...
    wb.Save
    wb.Close SaveChanges:=False
    ' Save As macro workbook / pdf
    ThisWorkbook.SaveAs Filename:=ThisWorkbook.Path & "\Report.xlsm", _
        FileFormat:=xlOpenXMLWorkbookMacroEnabled
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=ThisWorkbook.Path & "\Report.pdf"
End Sub

Sub FileDialogSelectFile()
    Dim strPath As Variant
    strPath = Application.GetOpenFilename( _
        FileFilter:="Excel/CSV Files (*.xlsx;*.xlsm;*.csv),*.xlsx;*.xlsm;*.csv", _
        Title:="Select exposure file", MultiSelect:=False)
    If strPath = False Then Exit Sub   ' cancelled
    MsgBox "Selected: " & strPath
    ' Folder picker:
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select output folder"
        If .Show = -1 Then MsgBox .SelectedItems(1)
    End With
End Sub

Sub FileSystemDemo()
    ' Late binding FileSystemObject
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Debug.Print fso.FileExists(ThisWorkbook.FullName)
    Debug.Print fso.GetExtensionName(ThisWorkbook.FullName)
    Debug.Print fso.GetBaseName(ThisWorkbook.FullName)
    If Not fso.FolderExists(ThisWorkbook.Path & "\Output") Then
        fso.CreateFolder ThisWorkbook.Path & "\Output"
    End If
    ' List files in folder
    Dim f As Object
    For Each f In fso.GetFolder(ThisWorkbook.Path).Files
        Debug.Print f.Name, f.Size
    Next f
    ' Built-in alternatives: Dir(), Kill, Name old As new, MkDir, FileCopy
    Debug.Print Dir(ThisWorkbook.Path & "\*.xlsx")
End Sub

Sub ReadWriteTextFile()
    Dim strPath As String: strPath = ThisWorkbook.Path & "\log.txt"
    Dim intFile As Integer: intFile = FreeFile
    Open strPath For Append As #intFile
    Print #intFile, Format(Now, "yyyy-mm-dd hh:nn:ss") & " Macro ran"
    Close #intFile
    ' Read whole file
    Dim strAll As String
    intFile = FreeFile
    Open strPath For Input As #intFile
    strAll = Input(LOF(intFile), intFile)
    Close #intFile
    Debug.Print Left(strAll, 200)
End Sub

Sub PrintSetupDemo()
    With ActiveSheet.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .FitToPage = True
        .FitToWidth = 1: .FitToHeight = 0
        .PrintTitleRows = "1:1"
    End With
    ActiveSheet.PrintPreview
End Sub
