Attribute VB_Name = "DropPopup"
Attribute VB_Base = "0{2E62CEA3-99B1-470C-98AD-50D727FDEC3D}{15FDE36D-9E8F-415F-B100-C1B4A80F9C27}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Sub UserForm_Initialize()
    Dim index As Long
    Dim btn As MSForms.CommandButton

    Me.Caption = "Drop"
    Me.BackColor = RGB(255, 214, 102)
    Me.StartUpPosition = 0
    Me.Width = 220
    Me.Height = 160
    If RootPopup.Visible Then
        Me.Left = RootPopup.Left + RootPopup.Width + 8
        Me.Top = RootPopup.Top + 80
    End If
    For index = 0 To 9
        Set btn = Me.Controls("Drop" & CStr(index))
        btn.Caption = CStr(index)
        btn.Left = 8 + (index Mod 5) * 40
        btn.Top = 8 + (index \ 5) * 32
        btn.Width = 36
        btn.Height = 26
    Next index
    DropClose.Caption = "Close"
    DropClose.Left = 8
    DropClose.Top = 84
    DropClose.Width = 72
    DropClose.Height = 22
    DropClose.Cancel = True
End Sub

Private Sub Drop0_Click()
    DigitBoard.DropDigit "0"
End Sub

Private Sub Drop1_Click()
    DigitBoard.DropDigit "1"
End Sub

Private Sub Drop2_Click()
    DigitBoard.DropDigit "2"
End Sub

Private Sub Drop3_Click()
    DigitBoard.DropDigit "3"
End Sub

Private Sub Drop4_Click()
    DigitBoard.DropDigit "4"
End Sub

Private Sub Drop5_Click()
    DigitBoard.DropDigit "5"
End Sub

Private Sub Drop6_Click()
    DigitBoard.DropDigit "6"
End Sub

Private Sub Drop7_Click()
    DigitBoard.DropDigit "7"
End Sub

Private Sub Drop8_Click()
    DigitBoard.DropDigit "8"
End Sub
Private Sub Drop9_Click()
    DigitBoard.DropDigit "9"
End Sub

Private Sub DropClose_Click()
    Unload Me
End Sub
