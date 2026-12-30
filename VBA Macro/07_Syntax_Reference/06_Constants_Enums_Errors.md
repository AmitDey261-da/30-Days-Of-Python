# 06 — Constants, Enums and Error Numbers, Descriptive

For Amit. Simple English. **What / Why / When** for every constant family.
Rule: use named constants, never magic numbers — `xlUp` not `-4162`.
Code reads like English, interviewer impressed, future-you understands.

---

## 1. VBA string constants

| Constant | Value | What / When |
|---|---|---|
| `vbCrLf` | Carriage return + line feed | New line in MsgBox / text file. `MsgBox "Line1" & vbCrLf & "Line2"` |
| `vbCr` / `vbLf` | CR only / LF only | Mac/Unix files; cell line break is `vbLf` = `Chr(10)` |
| `vbTab` | Tab character | Align text, TSV files |
| `vbNullString` | Empty string pointer | Faster/cleaner than `""`; API calls need it sometimes |
| `vbNullChar` | Chr(0) | End of C string in API |
| `vbBack` | Backspace | KeyPress checks |
| `vbFormFeed`, `vbVerticalTab` | Page/vertical tab | Printing legacy |

## 2. MsgBox constants

Buttons (add together): `vbOKOnly 0`, `vbOKCancel 1`, `vbAbortRetryIgnore 2`,
`vbYesNoCancel 3`, `vbYesNo 4`, `vbRetryCancel 5`.
Icons: `vbCritical 16` (red X), `vbQuestion 32`, `vbExclamation 48` (warning),
`vbInformation 64`.
Default button: `vbDefaultButton1 0`, `vbDefaultButton2 256`, `vbDefaultButton3 512`.
Other: `vbApplicationModal 0`, `vbSystemModal 4096`, `vbMsgBoxHelpButton 16384`,
`vbMsgBoxRight 524288`, `vbMsgBoxRtlReading 1048576`.

Return values: `vbOK 1`, `vbCancel 2`, `vbAbort 3`, `vbRetry 4`, `vbIgnore 5`,
`vbYes 6`, `vbNo 7`.

```vba
If MsgBox("Overwrite report?", vbYesNo + vbExclamation, "Confirm") = vbNo Then Exit Sub
```
Mistake: dangerous action with Yes as default — use `vbDefaultButton2` so No is default.

## 3. Colour constants

`vbBlack, vbRed, vbGreen, vbYellow, vbBlue, vbMagenta, vbCyan, vbWhite`.
Custom: `RGB(31, 78, 120)` — professional navy. Theme colours: `rng.Font.ThemeColor`.
Mistake: `Interior.ColorIndex` (old 56-colour palette) vs `.Color` (full RGB) — use Color.

## 4. Comparison / date / misc VBA constants

| Constant | Use |
|---|---|
| `vbBinaryCompare 0`, `vbTextCompare 1`, `vbDatabaseCompare 2` | `InStr`, `StrComp`, Dictionary `CompareMode` — case sensitivity |
| `vbSunday 1` … `vbSaturday 7` | `Weekday` first-day argument |
| `vbUseSystemDayOfWeek 0`, `vbFirstJan1 1`, `vbFirstFourDays 2`, `vbFirstFullWeek 3` | `DatePart` week rules |
| `vbTrue -1`, `vbFalse 0` | Boolean values |
| `vbEmpty, vbNull, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate, vbString, vbObject, vbError, vbBoolean, vbVariant, vbArray` | `VarType()` results |
| `vbObjectError` | Base for custom error numbers: `Err.Raise vbObjectError + 1001` |

## 5. Excel direction / movement enums

| Constant | Value | Use |
|---|---|---|
| `xlUp` | -4162 | `End(xlUp)` last row |
| `xlDown` | -4121 | `End(xlDown)` |
| `xlToLeft` | -4159 | `End(xlToLeft)` last column |
| `xlToRight` | -4161 | `End(xlToRight)` |
| `xlShiftUp / xlShiftToLeft` | -4162 / -4159 | Delete shift direction |
| `xlShiftDown / xlShiftToRight` | -4121 / -4161 | Insert shift direction |

## 6. Excel general enums (most used)

| Family | Constants | When |
|---|---|---|
| Calculation | `xlCalculationAutomatic -4105`, `xlCalculationManual -4135`, `xlCalculationSemiautomatic 2` | Speed pattern |
| Sheet visible | `xlSheetVisible -1`, `xlSheetHidden 0`, `xlSheetVeryHidden 2` | Hide config sheet |
| File format | `xlOpenXMLWorkbookMacroEnabled 52` (.xlsm), `xlOpenXMLWorkbook 51` (.xlsx), `xlCSV 6`, `xlTextWindows 20`, `xlExcel12 50` (.xlsb), `xlPDF 57` (ExportAsFixedFormat type) | SaveAs |
| Paste | `xlPasteValues -4163`, `xlPasteFormulas -4123`, `xlPasteFormats -4122`, `xlPasteAll -4104`, `xlPasteColumnWidths 8` | PasteSpecial |
| Find | `xlValues -4163`, `xlFormulas -4123`, `xlComments -4144`; `xlWhole 1`, `xlPart 2`; `xlByRows 1`, `xlByColumns 2`; `xlNext 1`, `xlPrevious 2` | Range.Find |
| Sort | `xlAscending 1`, `xlDescending 2`; `xlYes 1`, `xlNo 2`, `xlGuess 0` (header); `xlSortOnValues 0` | Sort |
| SpecialCells | `xlCellTypeBlanks 4`, `xlCellTypeConstants 2`, `xlCellTypeFormulas -4123`, `xlCellTypeVisible 12`, `xlCellTypeLastCell 11`, `xlCellTypeComments -4144` | SpecialCells |
| Validation | `xlValidateList 3`, `xlValidateWholeNumber 1`, `xlValidateDecimal 2`, `xlValidateDate 4`, `xlValidateCustom 7`; `xlValidAlertStop 1`, `xlValidAlertWarning 2`, `xlValidAlertInformation 3` | Data validation |
| Conditional | `xlCellValue 1`, `xlExpression 2`, `xlGreater 5`, `xlLess 6`, `xlEqual 3`, `xlBetween 1`, `xlNotBetween 2` | FormatConditions |
| Filter | `xlAnd 1`, `xlOr 2`, `xlFilterValues 7`, `xlTop10Items 3`, `xlFilterDynamic 11` | AutoFilter |
| Chart type | `xlColumnClustered 51`, `xlBarClustered 57`, `xlLine 4`, `xlLineMarkers 65`, `xlPie 5`, `xlXYScatter 74`, `xlArea 1`, `xlDoughnut -4120` | ChartType |
| Pivot | `xlRowField 1`, `xlColumnField 2`, `xlPageField 3`, `xlDataField 4`, `xlHidden 0`; `xlSum -4157`, `xlCount -4112`, `xlAverage -4106`, `xlMax -4136`, `xlMin -4139` | PivotTable |
| Alignment | `xlLeft -4131`, `xlCenter -4108`, `xlRight -4152`, `xlTop -4160`, `xlBottom -4107` | Horizontal/VerticalAlignment |
| Borders | `xlEdgeLeft 7`, `xlEdgeTop 8`, `xlEdgeBottom 9`, `xlEdgeRight 10`, `xlInsideHorizontal 12`, `xlInsideVertical 11`; line style `xlContinuous 1`, `xlDash -4115`, `xlDot -4118`, `xlDouble -4119`; weight `xlThin 2`, `xlMedium -4138`, `xlThick 4` | Borders |
| Cursor | `xlWait 2`, `xlDefault -4143`, `xlIBeam 3`, `xlNorthwestArrow 1` | Application.Cursor |
| Window | `xlMaximized -4137`, `xlMinimized -4140`, `xlNormal -4143` | WindowState |
| Print | `xlLandscape 2`, `xlPortrait 1`; `xlPaperA4 9`, `xlPaperLetter 1` | PageSetup |
| Lookup return | `xlErrNA 2042`, `xlErrValue 2015`, `xlErrRef 2023`, `xlErrDiv0 2007`, `xlErrName 2029`, `xlErrNum 2036`, `xlErrNull 2000` | Compare error values: `If v = CVErr(xlErrNA)` |
| Table source | `xlSrcRange 1`, `xlSrcExternal 0` | ListObjects.Add |
| Data type (filter) | `xlTextValues`, `xlNumberValues` | — |

## 7. ADODB enums (late binding: use numbers or define Const)

| Family | Constants |
|---|---|
| CursorType | `adOpenForwardOnly 0` (fast read), `adOpenKeyset 1`, `adOpenDynamic 2`, `adOpenStatic 3` (count/bookmark) |
| LockType | `adLockReadOnly 1`, `adLockPessimistic 2`, `adLockOptimistic 3`, `adLockBatchOptimistic 4` |
| CommandType | `adCmdText 1` (SQL), `adCmdTable 2`, `adCmdStoredProc 4` |
| Parameter direction | `adParamInput 1`, `adParamOutput 2`, `adParamInputOutput 3`, `adParamReturnValue 4` |
| Data type | `adInteger 3`, `adDouble 5`, `adCurrency 6`, `adDate 7`, `adBoolean 11`, `adVarChar 200`, `adVarWChar 202`, `adLongVarWChar 203` |
| State | `adStateOpen 1`, `adStateClosed 0` — check before Close |
| Execute option | `adExecuteNoRecords 128` — INSERT/UPDATE faster |
| Schema | `adSchemaTables 20`, `adSchemaColumns 4` — OpenSchema |
| CursorLocation | `adUseServer 2`, `adUseClient 3` (needed for RecordCount with some providers) |

Professional trick with late binding: define your own `Const adOpenStatic As Long = 3`
at module top — readable without reference.

## 8. FileDialog / Office enums

`msoFileDialogOpen 1`, `msoFileDialogSaveAs 2`, `msoFileDialogFilePicker 3`,
`msoFileDialogFolderPicker 4`. Shape: `msoShapeRectangle 1`, `msoShapeOval 9`,
`msoShapeRoundedRectangle 5`. TriState: `msoTrue -1`, `msoFalse 0`.

## 9. Error numbers — know these cold

| Number | Message | Typical cause / fix |
|---|---|---|
| 5 | Invalid procedure call or argument | Bad argument, e.g. `Left(s, -1)` |
| 6 | Overflow | Integer > 32767 — use Long |
| 7 | Out of memory | Huge array / infinite recursion |
| 9 | Subscript out of range | Sheet/array index doesn't exist — renamed sheet |
| 11 | Division by zero | Check denominator |
| 13 | Type mismatch | Text into number variable |
| 53 | File not found | Wrong path |
| 55 | File already open | Open file twice for output |
| 57 | Device I/O error | Network drive dropped |
| 58 | File already exists | Name/Rename collision |
| 62 | Input past end of file | Reading beyond EOF |
| 70 | Permission denied | File locked / read-only |
| 75 | Path/File access error | Folder missing |
| 76 | Path not found | Folder typo |
| 91 | Object variable not set | Forgot `Set`, or Find returned Nothing |
| 92 | For loop not initialized | Jumped into loop with GoTo |
| 94 | Invalid use of Null | Null into String variable — use Variant/Nz pattern |
| 100 | Application-defined error | Generic |
| 1004 | Application-defined or object-defined error | **Excel's everything error**: protected sheet, bad range, SpecialCells none, PasteSpecial no copy |
| 424 | Object required | Missing Set / wrong type |
| 438 | Object doesn't support property/method | Typo in property name (late binding hides until run) |
| 440 | Automation error | COM object failed |
| 445 | Object doesn't support this action | — |
| 448 | Named argument not found | Wrong parameter name |
| 449 | Argument not optional | Missing required argument |
| 450 | Wrong number of arguments | — |
| 457 | Key already associated | Dictionary duplicate Add — check `.Exists` |
| 462 | Remote server machine does not exist | Outlook/Word instance closed |
| 1004 / -2147217900 etc. | ADODB errors | SQL syntax, login failed — read `Err.Description` + `Connection.Errors` |
| -2147024891 | Access denied (COM) | Permissions |
| -2147467259 | Unspecified error (COM) | Often file locked / provider |

Err object: `Err.Number`, `Err.Description`, `Err.Source`, `Err.Clear`,
`Err.Raise Number, Source, Description`.
Pattern: `If Err.Number <> 0 Then ... Err.Clear`.

## Interview one-liners

- "Named constants over magic numbers — xlUp, not -4162."
- "Error 91 = forgot Set or Find returned Nothing. Error 9 = renamed sheet. Error 1004 = Excel generic."
- "vbDefaultButton2 makes No the safe default on destructive prompts."
- "Late binding ADODB: define enum constants myself at module top."
