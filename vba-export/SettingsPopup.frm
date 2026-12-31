Attribute VB_Name = "SettingsPopup"
Attribute VB_Base = "0{C27158D4-CC2C-40A3-B9FD-C43FFC70390D}{6EC0F873-E6A4-4459-A099-5209E1318C2F}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Settings"
    Me.backColor = RGB(255, 214, 102)
    Me.StartUpPosition = 0
    PlaceControls
    If RootPopup.Visible Then
        Me.Left = RootPopup.Left + RootPopup.width + 8
        Me.Top = RootPopup.Top + 40
    End If
    RefreshView
End Sub

Private Sub PlaceControls()
    SetFontLabel.Left = 8
    SetFontLabel.Top = 14
    SetFontLabel.width = 78
    SetFontLabel.height = 16
    SetFontDown.Left = 92
    SetFontDown.Top = 8
    SetFontDown.width = 40
    SetFontDown.height = 22
    SetFontDown.Caption = "A-"
    SetFontUp.Left = 138
    SetFontUp.Top = 8
    SetFontUp.width = 40
    SetFontUp.height = 22
    SetFontUp.Caption = "A+"
    SetTheme.Left = 8
    SetTheme.Top = 44
    SetTheme.width = 88
    SetTheme.height = 22
    SetClose.Left = 104
    SetClose.Top = 44
    SetClose.width = 64
    SetClose.height = 22
    SetClose.Caption = "Close"
End Sub
Public Sub RefreshView()
    SetFontLabel.Caption = "Font " & CStr(RootPopup.FontCaption())
    SetTheme.Caption = RootPopup.ThemeCaption()
End Sub

Private Sub SetFontDown_Click()
    RootPopup.AdjustFont -1
    RefreshView
End Sub

Private Sub SetFontUp_Click()
    RootPopup.AdjustFont 1
    RefreshView
End Sub

Private Sub SetTheme_Click()
    RootPopup.CycleTheme
    RefreshView
End Sub

Private Sub SetClose_Click()
    Unload Me
End Sub
