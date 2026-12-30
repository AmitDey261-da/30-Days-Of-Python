# 05 — UserForm and Every Control, Descriptive

For Amit. Simple English. Every control: **What / Why / When**, key **Properties**,
**Methods**, **Events**, **Example**, **Common mistake**.

Naming convention (professional): `frmMain`, `txtName`, `cboState`, `lstFiles`,
`chkInclude`, `optMale`, `btnRun`, `lblStatus`, `fraOptions`, `imgLogo`, `tglAdvanced`,
`spnYear`, `scrPercent`, `mpgTabs`, `tbsTabs`, `refRange`.

Common properties of almost every control:
`Name, Caption/Text, Left, Top, Width, Height, Visible, Enabled, TabIndex, TabStop,
Font, ForeColor, BackColor, ControlTipText (tooltip), Tag (store hidden data), Locked`.

Common events: `Click, DblClick, Enter, Exit, KeyDown, KeyPress, KeyUp, MouseDown,
MouseMove, MouseUp, Change, AfterUpdate, BeforeUpdate`.

---

## 1. UserForm itself

**What:** dialog window you design. **Why:** professional input instead of InputBox chains.
**When:** data entry, file picker + options + Run button, dashboards.

| Property/Method/Event | Meaning |
|---|---|
| `.Caption` | Title bar text |
| `.Show` / `.Show vbModeless` | Display. Modal (default) blocks Excel; modeless lets user click cells — needed with RefEdit |
| `.Hide` | Hide but keep values in memory |
| `Unload Me` | Close and destroy; values lost |
| `.Width/.Height/.Left/.Top`, `.StartUpPosition` | Size/position. `1` = center owner |
| `.BackColor`, `.Picture`, `.PictureAlignment` | Background |
| `.ScrollBars`, `.ScrollHeight/Width`, `.Zoom` | Scrollable / scaled form |
| `.Enabled`, `.MousePointer` | Disable form; cursor `fmMousePointerHourGlass` while working |
| `UserForm_Initialize` | Runs when form loads — fill ComboBoxes, set defaults. **Most important event** |
| `UserForm_Activate` | Every time form becomes active |
| `UserForm_QueryClose(Cancel, CloseMode)` | User clicks X (`CloseMode=0`); set `Cancel=True` to stop. Ask "Save?" here |
| `UserForm_Terminate` | After unload — cleanup |
| `UserForm_Click / KeyDown` | Form-level clicks/keys. Set `.KeyPreview=True` to catch keys before controls |

Mistakes: putting setup in Activate (runs many times) instead of Initialize;
`Unload` when you wanted `Hide` (values lost); modal form + RefEdit (user can't select cells).

```vba
Private Sub UserForm_Initialize()
    cboState.List = Array("FL", "TX", "LA", "NY")
    cboState.ListIndex = 0
    txtYear.Value = Year(Date)
End Sub
```

---

## 2. Label — `lbl`

**What:** display text only. **Why:** captions, instructions, status, results.
Properties: `Caption, AutoSize, WordWrap, TextAlign, Font, ForeColor, BackColor,
BorderStyle, Accelerator` (Alt+key shortcut).
Events: `Click` rarely used.
Example: `lblStatus.Caption = "Processing 5,000 rows..."` then `Me.Repaint` to refresh.
Mistake: using Label for input; forgetting `Repaint` — status never updates during long macro
(use `DoEvents` carefully or Repaint).

## 3. TextBox — `txt`

**What:** typed input. **Why:** names, numbers, paths, search text.
Properties: `Text/Value, MultiLine, ScrollBars, PasswordChar ("*"), MaxLength,
Locked, Enabled, SelStart/SelLength/SelText, TextAlign, EnterKeyBehavior, TabKeyBehavior`.
Events: `Change` (every keystroke), `AfterUpdate` (leaving, value changed),
`BeforeUpdate(Cancel)` (validate!), `Enter, Exit, KeyPress(KeyAscii)` (block letters/numbers).
Methods: `SetFocus`.
Mistakes: TextBox value is **always String** — `CDbl(txtAmount.Value)` before maths,
validate `IsNumeric` first. `Change` event firing during Initialize fill.

```vba
Private Sub txtAmount_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If Not (Chr(KeyAscii) Like "[0-9.]") And KeyAscii <> 8 Then KeyAscii = 0
End Sub
```

## 4. ComboBox — `cbo`

**What:** dropdown list + optional typing. **Why:** choose state/peril/year from list.
Properties: `List, ListIndex (-1 = none), Value/Text, Style`
(`fmStyleDropDownCombo`=type allowed, `fmStyleDropDownList`=list only — **prefer list only**),
`RowSource` (sheet range — careful, live link), `ColumnCount, ColumnWidths, BoundColumn,
TextColumn, ListRows, MatchRequired, ShowDropButtonWhen`.
Methods: `AddItem item, index`, `RemoveItem index`, `Clear`, `DropDown`.
Events: `Change, Click, AfterUpdate`.
Mistakes: `ListIndex = -1` not checked → error; RowSource with deleted sheet;
filling via AddItem loop when `List = array/range.Value` is one line.

```vba
cboState.List = wsLookup.Range("A2:A51").Value   ' fast fill
If cboState.ListIndex = -1 Then MsgBox "Select state": Exit Sub
```

## 5. ListBox — `lst`

**What:** visible list, single or multi-select. **Why:** choose files/clients/states, show results.
Properties: `List, ListIndex, MultiSelect` (`fmMultiSelectSingle/Multi/Extended`),
`Selected(i)` boolean per row, `ColumnCount, ColumnWidths, BoundColumn, ListStyle`
(`fmListStyleOption` = checkboxes!), `RowSource, TopIndex`.
Methods: `AddItem, RemoveItem, Clear`.
Events: `Click, DblClick, Change`.
Mistakes: reading `Value` in multi-select (use loop over `Selected`);
header row not supported natively — fake with Label above.

```vba
Dim i As Long
For i = 0 To lstStates.ListCount - 1
    If lstStates.Selected(i) Then Debug.Print lstStates.List(i)
Next i
```

## 6. CheckBox — `chk`

**What:** on/off tick. **Why:** include/exclude options.
Properties: `Value` True/False (or Null if `TripleState=True`), `Caption, Alignment`.
Events: `Click, Change`.
Example: `If chkIncludeFlood.Value Then ...`
Mistake: comparing `= "True"` string.

## 7. OptionButton — `opt`

**What:** radio button, one choice in group. **Why:** mutually exclusive choice
(report type: Summary / Detail / Both). Group by placing inside same Frame,
or same `GroupName` property.
Properties: `Value, Caption, GroupName`.
Events: `Click, Change`.
Mistake: all OptionButtons on form = one group; use Frames for separate groups.

## 8. ToggleButton — `tgl`

**What:** button that stays pressed. **Why:** Advanced options on/off, filter toggle.
Properties: `Value` True=pressed, `Caption, Picture`.
Events: `Click, Change`.

## 9. Frame — `fra`

**What:** box grouping controls. **Why:** OptionButton groups, visual sections,
enable/disable whole group at once.
Properties: `Caption, Enabled, Visible, ScrollBars, Zoom`.
Mistake: controls drawn then frame dragged over them are NOT inside frame —
draw frame first, then controls inside. Check with drag: group moves together.

## 10. CommandButton — `btn`

**What:** clickable button. **Why:** Run, Browse, Cancel, Close.
Properties: `Caption, Default` (Enter key triggers — set on OK/Run),
`Cancel` (Esc triggers — set on Cancel button), `Accelerator`, `Enabled, Picture`.
Events: `Click` (main), `MouseDown/Up`.
Mistakes: no validation before Run; double-click runs twice — disable button during run:
`btnRun.Enabled = False ... btnRun.Enabled = True`.

## 11. Image — `img`

**What:** picture/logo. Properties: `Picture` (LoadPicture path), `PictureSizeMode`
(`fmPictureSizeModeStretch/Clip/Zoom`), `BorderStyle`.
Example: `imgLogo.Picture = LoadPicture(ThisWorkbook.Path & "\logo.png")`
Mistake: hard-coded path breaks on other PC.

## 12. ScrollBar — `scr` and SpinButton — `spn`

**What:** slide/step numeric value. **Why:** year selector, percentage, threshold.
Properties: `Value, Min, Max, SmallChange, LargeChange, Orientation`.
Events: `Change, Scroll`.
Pattern: SpinButton + TextBox pair:
```vba
Private Sub spnYear_Change()
    txtYear.Value = spnYear.Value
End Sub
```
Mistake: Min/Max not set (default 0–32767).

## 13. TabStrip — `tbs` vs MultiPage — `mpg`

**TabStrip:** tabs only, one shared area — you show/hide controls yourself in `Change` event.
**MultiPage:** each page has own controls — **prefer MultiPage** for wizard/settings forms.
MultiPage properties: `Value` (page index), `Pages(i).Caption`, `Pages.Add`, `Style`.
Events: `Change`.
Mistake: TabIndex order across pages confusing keyboard users — set TabIndex per page.

## 14. RefEdit — `ref`

**What:** select range with mouse like Excel dialogs. **Why:** user picks data range.
Properties: `Value` returns address text `"Sheet1!$A$1:$F$100"`.
Events: `BeforeDragOver, BeforeDropOrPaste`.
Mistakes: form must be **modeless** or user can't click cells; RefEdit + modal = frozen feel.
Validate: `Set rng = Range(refData.Value)` inside On Error.

---

## 15. MSForms constants (memorise common)

| Constant | Value | Use |
|---|---|---|
| `fmStyleDropDownList` | 2 | ComboBox list-only |
| `fmMultiSelectMulti` | 1 | ListBox checkboxes multi |
| `fmListStyleOption` | 1 | ListBox with checkbox squares |
| `fmScrollBarsVertical` | 2 | TextBox/Form scrollbar |
| `fmPictureSizeModeZoom` | 3 | Image fit |
| `fmMousePointerHourGlass` | 11 | Busy cursor |
| `fmBorderStyleSingle` | 1 | Border |
| `fmTextAlignCenter` | 2 | Center text |
| `fmKey...` | — | Key codes in KeyDown |

## 16. Dynamic controls (advanced)

```vba
Dim ctl As MSForms.Control
Set ctl = Me.Controls.Add("Forms.TextBox.1", "txtDynamic", True)
ctl.Left = 20: ctl.Top = 40: ctl.Width = 150
```
Events for dynamic controls need a **class module with WithEvents** — classic advanced
interview topic. `Me.Controls.Remove "txtDynamic"` to delete.

## 17. Validation pattern (professional)

```vba
Private Sub btnRun_Click()
    If cboState.ListIndex = -1 Then
        MsgBox "Please select a state.", vbExclamation
        cboState.SetFocus: Exit Sub
    End If
    If Not IsNumeric(txtYear.Value) Then
        MsgBox "Year must be a number.", vbExclamation
        txtYear.SetFocus: Exit Sub
    End If
    Me.Hide
    Call RunReport(cboState.Value, CLng(txtYear.Value))
    Unload Me
End Sub
```

## Interview one-liners

- "Initialize fills controls; QueryClose guards the X button; Hide keeps values, Unload destroys."
- "ComboBox Style DropDownList prevents free typing — data quality at source."
- "OptionButtons group by Frame or GroupName."
- "TextBox always returns String — convert and validate."
- "Modeless form + RefEdit lets user select cells; modal blocks Excel."
