Attribute VB_Name = "ActionsMenu"
Attribute VB_Base = "0{0A5DAC61-1404-487C-B8E1-D40FFF813992}{3A71F9CA-478C-4A74-9BE5-22B969D1A7F6}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Actions"
    Me.BackColor = RGB(255, 214, 102)
    Me.StartUpPosition = 0
    Me.Width = 208
    Me.Height = 200
    PlaceButtons
    If RootPopup.Visible Then
        Me.Left = RootPopup.Left + RootPopup.Width + 8
        Me.Top = RootPopup.Top
    End If
End Sub

Private Sub PlaceButtons()
    PlaceOne ActInvert, 8, 8, "Invert +/-"
    PlaceOne ActOpposite, 104, 8, "Opposite"
    PlaceOne ActReverse, 8, 36, "Reverse"
    PlaceOne ActClear, 104, 36, "Clear"
    PlaceOne ActColors, 8, 64, "Colors"
    PlaceOne ActClose, 104, 64, "Close"
    PlaceOne ActAddTimes, 8, 92, "Add x"
    PlaceOne ActTimes, 104, 92, "Times"
    PlaceOne ActRotate, 8, 120, "Rotate"
    PlaceOne ActDrop, 104, 120, "Drop"
    PlaceOne ActTint, 8, 148, "Root tint"
End Sub

Private Sub PlaceOne(ByVal btn As MSForms.CommandButton, ByVal leftPos As Single, ByVal topPos As Single, ByVal captionText As String)
    btn.Left = leftPos
    btn.Top = topPos
    btn.Width = 88
    btn.Height = 22
    btn.Caption = captionText
End Sub

Private Sub ActInvert_Click()
    DigitBoard.ToggleSign
End Sub

Private Sub ActOpposite_Click()
    DigitBoard.ToggleOppos
End Sub

Private Sub ActReverse_Click()
    DigitBoard.ReverseDigits
End Sub

Private Sub ActClear_Click()
    DigitBoard.ClearSelected
End Sub

Private Sub ActColors_Click()
    DigitBoard.ToggleDigitColors
End Sub

Private Sub ActAddTimes_Click()
    DigitBoard.RepeatAdd
End Sub

Private Sub ActTimes_Click()
    DigitBoard.StepMultiply
End Sub

Private Sub ActRotate_Click()
    DigitBoard.RotateSelection
End Sub

Private Sub ActDrop_Click()
    DigitBoard.ShowDropForm
End Sub

Private Sub ActTint_Click()
    DigitBoard.ToggleRootTint
End Sub

Private Sub ActClose_Click()
    Unload Me
End Sub
