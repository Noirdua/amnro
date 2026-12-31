Attribute VB_Name = "StepsForm"
Attribute VB_Base = "0{58543E7C-9B12-47B1-9847-F33DFEE1120C}{57B11BA3-70B3-48AD-AEA4-CE9AA72B30AC}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private mKind As String
Private mPad As Boolean
Private mGap As Boolean
Private mDown As Boolean
Private mDigitStack As Boolean

Public Sub Prepare(ByVal kind As String)
    Dim numberText As String
    Dim stepText As String
    Dim timesText As String

    mKind = kind
    Me.Caption = "Steps"
    Me.backColor = RGB(255, 214, 102)
    Me.StartUpPosition = 0
    Me.width = 260
    Me.height = 236
    If RootPopup.Visible Then
        Me.Left = RootPopup.Left + RootPopup.width + 8
        Me.Top = RootPopup.Top + 72
    End If
    mPad = True
    mGap = False
    mDown = False
    mDigitStack = False
    PlaceControls
    DigitBoard.StepDefaults kind, numberText, stepText, timesText
    SeqNumberBox.text = numberText
    SeqStepBox.text = stepText
    SeqTimesBox.text = timesText
    If kind = "add" Then
        Me.Caption = "Add x"
        SeqStepLabel.Visible = True
        SeqStepBox.Visible = True
        SeqTimesLabel.Top = 68
        SeqTimesBox.Top = 64
    Else
        Me.Caption = "Times"
        SeqStepLabel.Visible = False
        SeqStepBox.Visible = False
        SeqTimesLabel.Top = 40
        SeqTimesBox.Top = 36
    End If
    RefreshPreview
End Sub

Private Sub PlaceControls()
    SeqNumberLabel.Caption = "Number"
    SeqNumberLabel.Left = 8
    SeqNumberLabel.Top = 12
    SeqNumberLabel.width = 52
    SeqNumberLabel.height = 16
    SeqNumberBox.Left = 68
    SeqNumberBox.Top = 8
    SeqNumberBox.width = 72
    SeqNumberBox.height = 20
    SeqStepLabel.Caption = "Add"
    SeqStepLabel.Left = 8
    SeqStepLabel.Top = 40
    SeqStepLabel.width = 52
    SeqStepLabel.height = 16
    SeqStepBox.Left = 68
    SeqStepBox.Top = 36
    SeqStepBox.width = 72
    SeqStepBox.height = 20
    SeqTimesLabel.Caption = "Times"
    SeqTimesLabel.Left = 8
    SeqTimesLabel.width = 52
    SeqTimesLabel.height = 16
    SeqTimesBox.Left = 68
    SeqTimesBox.width = 72
    SeqTimesBox.height = 20
    SeqPreview.Left = 8
    SeqPreview.Top = 120
    SeqPreview.width = 236
    SeqPreview.height = 36
    SeqPreview.WordWrap = True
    SeqFormulaBox.Left = 8
    SeqFormulaBox.Top = 160
    SeqFormulaBox.width = 236
    SeqFormulaBox.height = 18
    SeqFormulaBox.Locked = True
    SeqFormulaBox.TabStop = False
    PlaceToggle SeqPadBtn, 8
    PlaceToggle SeqGapBtn, 36
    PlaceToggle SeqDownBtn, 64
    PlaceToggle SeqDigitsBtn, 92
    SeqWrite.Caption = "Write"
    SeqWrite.Left = 8
    SeqWrite.Top = 186
    SeqWrite.width = 72
    SeqWrite.height = 22
    SeqWrite.Default = True
    SeqClose.Caption = "Close"
    SeqClose.Left = 88
    SeqClose.Top = 186
    SeqClose.width = 72
    SeqClose.height = 22
    SeqClose.Cancel = True
    UpdateToggles
End Sub

Private Sub PlaceToggle(ByVal btn As MSForms.CommandButton, ByVal topPos As Single)
    btn.Left = 150
    btn.Top = topPos
    btn.width = 92
    btn.height = 20
End Sub

Private Sub UpdateToggles()
    If mPad Then
        SeqPadBtn.Caption = "Pad on"
    Else
        SeqPadBtn.Caption = "Pad off"
    End If
    If mGap Then
        SeqGapBtn.Caption = "Gap on"
    Else
        SeqGapBtn.Caption = "Gap off"
    End If
    If mDown Then
        SeqDownBtn.Caption = "Down"
    Else
        SeqDownBtn.Caption = "Across"
    End If
    If mDigitStack Then
        SeqDigitsBtn.Caption = "Digits"
    Else
        SeqDigitsBtn.Caption = "Rows"
    End If
    SeqDigitsBtn.Enabled = mDown
End Sub

Private Sub RefreshPreview()
    SeqPreview.Caption = DigitBoard.StepPreview(mKind, SeqNumberBox.text, SeqStepBox.text, SeqTimesBox.text, mPad)
    SeqFormulaBox.text = DigitBoard.StepFormula(mKind, SeqNumberBox.text, SeqStepBox.text, SeqTimesBox.text, mGap, mPad, mDown, mDigitStack)
End Sub

Private Sub SeqNumberBox_Change()
    RefreshPreview
End Sub

Private Sub SeqStepBox_Change()
    RefreshPreview
End Sub

Private Sub SeqTimesBox_Change()
    RefreshPreview
End Sub

Private Sub SeqWrite_Click()
    Dim message As String

    message = DigitBoard.ApplyStepInput(mKind, SeqNumberBox.text, SeqStepBox.text, SeqTimesBox.text, mGap, mPad, mDown, mDigitStack)
    If Len(message) > 0 Then
        SeqPreview.Caption = message
        Exit Sub
    End If
    SeqPreview.Caption = "Wrote " & DigitBoard.StepPreview(mKind, SeqNumberBox.text, SeqStepBox.text, SeqTimesBox.text, mPad)
End Sub

Private Sub SeqPadBtn_Click()
    mPad = Not mPad
    UpdateToggles
    RefreshPreview
End Sub

Private Sub SeqGapBtn_Click()
    mGap = Not mGap
    UpdateToggles
    RefreshPreview
End Sub

Private Sub SeqDownBtn_Click()
    mDown = Not mDown
    UpdateToggles
    RefreshPreview
End Sub
Private Sub SeqDigitsBtn_Click()
    mDigitStack = Not mDigitStack
    UpdateToggles
    RefreshPreview
End Sub

Private Sub SeqClose_Click()
    Unload Me
End Sub
