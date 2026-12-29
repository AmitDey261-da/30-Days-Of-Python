VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsExposureRecord"
Option Explicit
'====================================================================
' Class module example. Import like a .bas (File > Import File).
' A class is a blueprint; each object is one location record.
' Usage:
'   Dim rec As New clsExposureRecord
'   rec.ID = "LOC001": rec.State = "FL": rec.TIV = 500000
'   Debug.Print rec.RiskBand
'====================================================================

Private mID As String
Private mState As String
Private mTIV As Double
Private mPremium As Double
Private mLoss As Double

Public Property Get ID() As String: ID = mID: End Property
Public Property Let ID(v As String): mID = Trim(v): End Property

Public Property Get State() As String: State = mState: End Property
Public Property Let State(v As String): mState = UCase(Trim(v)): End Property

Public Property Get TIV() As Double: TIV = mTIV: End Property
Public Property Let TIV(v As Double)
    If v < 0 Then Err.Raise vbObjectError + 1001, "clsExposureRecord", "TIV cannot be negative"
    mTIV = v
End Property

Public Property Get Premium() As Double: Premium = mPremium: End Property
Public Property Let Premium(v As Double): mPremium = v: End Property

Public Property Get Loss() As Double: Loss = mLoss: End Property
Public Property Let Loss(v As Double): mLoss = v: End Property

Public Property Get LossRatio() As Double
    If mPremium = 0 Then LossRatio = 0 Else LossRatio = mLoss / mPremium
End Property

Public Property Get RiskBand() As String
    Select Case mTIV
        Case Is >= 5000000: RiskBand = "Very High"
        Case Is >= 1000000: RiskBand = "High"
        Case Is >= 250000: RiskBand = "Medium"
        Case Else: RiskBand = "Low"
    End Select
End Property

Public Sub PrintSummary()
    Debug.Print mID, mState, Format(mTIV, "#,##0"), RiskBand, Format(LossRatio, "0.0%")
End Sub

Private Sub Class_Initialize()
    mState = "NA"
End Sub

Private Sub Class_Terminate()
    ' cleanup when object destroyed (Set rec = Nothing)
End Sub
