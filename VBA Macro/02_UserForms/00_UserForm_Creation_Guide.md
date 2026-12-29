# UserForm Creation Guide — Step by Step (Basic to Expert)

A UserForm is a popup window you design: text boxes, buttons, dropdowns.
User fills it, clicks button, your code runs. Professional tools use UserForms.

## 1. Create your first UserForm (5 minutes)

1. Save workbook as `.xlsm`. Press **Alt+F11** (VBA Editor).
2. Menu **Insert > UserForm**. A blank form + Toolbox appear.
   Toolbox missing? **View > Toolbox**.
3. Press **F4** (Properties window). Change:
   - `(Name)` = `frmMain`  ← code name, no spaces
   - `Caption` = `Exposure Tool` ← title user sees
4. From Toolbox, drag controls onto form:
   - **Label** — fixed text. Name `lblTitle`, Caption `Select State:`
   - **TextBox** — user typing. Name `txtName`
   - **ComboBox** — dropdown. Name `cboState`
   - **ListBox** — list to select. Name `lstStates`
   - **CommandButton** — button. Name `cmdRun`, Caption `Run Analysis`
   - **CheckBox** — tick box. Name `chkIncludeLoss`
   - **OptionButton** — radio, one choice in a Frame. Name `optSummary`
   - **Frame** — box grouping OptionButtons. Name `fraReportType`
   - **MultiPage** — tabs. Pages named Page1, Page2…
   - **Image** — picture/logo.
5. Align: select controls, **Format > Align / Make Same Size**.
6. **Double-click the form** → code window opens. Delete all, paste code from
   `frmMain_code.txt`. Double-click a button to create its Click event.
7. Run form: in a module write `Sub ShowForm(): frmMain.Show: End Sub`, press F5.
   Or select form in editor, press F5.
8. Add a button on sheet: Developer tab > Insert > Button (Form Control) →
   assign macro `ShowForm`.

## 2. Naming rule (professional)

`frm` form, `txt` TextBox, `cbo` ComboBox, `lst` ListBox, `cmd` CommandButton,
`chk` CheckBox, `opt` OptionButton, `lbl` Label, `fra` Frame, `mpg` MultiPage.
Example: `txtPremium`, `cmdCalculate`, `cboState`.

## 3. Important events

| Event | When it runs |
|---|---|
| `UserForm_Initialize` | Form created, before showing. Fill ComboBox/ListBox here. |
| `UserForm_Activate` | Form becomes active/shown. |
| `cmdRun_Click` | Button clicked. Main work here. |
| `txtName_Change` | Every keystroke in textbox. |
| `cboState_Change` | Dropdown selection changed. |
| `UserForm_QueryClose` | User tries to close (X button). Ask "Are you sure?" |
| `UserForm_Terminate` | Form destroyed from memory. |

## 4. Show, hide, close

```vba
frmMain.Show              ' modal: user must finish form first (default)
frmMain.Show vbModeless   ' modeless: user can click sheet also
Me.Hide                   ' hide but keep values in memory
Unload Me                 ' close and destroy, values lost
```

`Me` = the form itself, inside form code.

## 5. Fill controls with data

```vba
Private Sub UserForm_Initialize()
    cboState.List = Array("FL", "TX", "LA", "CA", "OK")
    cboState.Value = "FL"
    lstStates.List = ThisWorkbook.Worksheets("Data").Range("A2:A10").Value
    txtPremium.Value = "100000"
End Sub
```

## 6. Read user input + validation (always validate!)

```vba
Private Sub cmdRun_Click()
    If Trim(txtName.Value) = "" Then
        MsgBox "Please enter name.", vbExclamation: txtName.SetFocus: Exit Sub
    End If
    If Not IsNumeric(txtPremium.Value) Then
        MsgBox "Premium must be a number.", vbExclamation: Exit Sub
    End If
    MsgBox "State: " & cboState.Value & ", Premium: " & txtPremium.Value
End Sub
```

## 7. ListBox multi-select, ComboBox search

- ListBox `MultiSelect` property: `fmMultiSelectMulti` for many selections.
  Loop `lstStates.Selected(i)` to collect.
- ComboBox `MatchEntry` helps typing search. `Style = fmStyleDropDownList`
  forces selection from list only (no free typing).

## 8. Progress bar (simulated)

VBA has no built-in progress bar in standard Toolbox. Simulate with a Label
whose Width grows, or use `Application.StatusBar = "Processing row " & i`.
Always reset: `Application.StatusBar = False`.
Example code in `frmMain_code.txt` (`UpdateProgress`).

## 9. Dynamic controls (create at runtime)

```vba
Dim txt As MSForms.TextBox
Set txt = Me.Controls.Add("Forms.TextBox.1", "txtDynamic", True)
txt.Left = 20: txt.Top = 20: txt.Width = 150
```

Expert topic; design-time controls are enough for 95% work.

## 10. Pass data between form and module

- Simple: public variables in a module: `Public gstrSelectedState As String`.
- Better: form properties, or read control values before `Unload`.
- Pattern: button validates → saves values to public variables → `Me.Hide` →
  module reads variables → `Unload frmMain`.

## 11. Common mistakes

- Forgetting `Unload Me` (form stays in memory, old values return).
- Code in wrong place: form code must be in form module, not standard module.
- Renaming control after writing code (event code disconnects).
- Not validating empty/non-numeric input.
- Modal form + trying to click sheet (use `vbModeless` if needed).

Now build `frmMain` using `frmMain_code.txt`, then the sample project form.
