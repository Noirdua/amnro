Attribute VB_Name = "RootPopup"
Attribute VB_Base = "0{3523DBC4-BB83-4E31-98FF-3A23D0A8410D}{81E50A13-F842-4DC7-BD93-0899DB24C300}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hwnd As LongPtr) As Long

Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000
Private Const WS_MAXIMIZEBOX As Long = &H10000

Private mSum As String
Private mSteps As String
Private mRoot As String
Private mOppos As String
Private mSign As String
Private mNumber As String
Private mGauss As String
Private mLetters As String
Private mAll As String
Private mFontSize As Long
Private mTheme As Long
Private mReady As Boolean
Private mGridRows As Long
Private mFactRows As Long
Private mGridCols As Long

Public Sub ApplyFacts(ByVal sumLine As String, ByVal rootText As String, Optional ByVal steps As String = "", Optional ByVal opposLine As String = "", Optional ByVal signLine As String = "", Optional ByVal numberText As String = "", Optional ByVal gaussLine As String = "", Optional ByVal letterLine As String = "")
    mSum = sumLine
    mSteps = steps
    mRoot = rootText
    mOppos = opposLine
    mSign = signLine
    mNumber = numberText
    mGauss = gaussLine
    mLetters = letterLine
    mAll = FullText()
    If Len(rootText) = 0 Then
        RootCaption.Caption = "Select digits" & vbCrLf & "oppos 0=9, 1=8, 2=7, 3=6, 4=5"
        rootValue.Caption = "-"
        mOppos = "oppos 0=9, 1=8, 2=7, 3=6, 4=5"
        mAll = mOppos
    Else
        RootCaption.Caption = "Facts"
        rootValue.Caption = rootText
    End If
    BuildFactGrid FactSpec()
    BuildLetterGrid mLetters
    FitToText SummaryCaption()
    GrowForGrid
    ArrangeControls
    PlaceOverlay
    EnableResize
End Sub

Public Sub SetColorMode(ByVal isOn As Boolean)
    If isOn Then
        ColorToggle.Caption = "Color on"
    Else
        ColorToggle.Caption = "Color off"
    End If
End Sub

Public Sub CopyPiece(ByVal which As String)
    Dim textValue As String

    Select Case LCase$(which)
        Case "sum"
            textValue = mSum
        Case "step"
            textValue = mSteps
        Case "root"
            textValue = mRoot
        Case "oppos"
            textValue = mOppos
        Case "number"
            textValue = mNumber
        Case "gauss"
            textValue = mGauss
        Case "letters"
            textValue = mLetters
        Case "all"
            textValue = mAll
        Case Else
            textValue = ""
    End Select
    CopyText textValue, which
End Sub

Private Function FullText() As String
    Dim textValue As String

    textValue = SummaryCaption()
    textValue = AppendLine(textValue, Replace$(mLetters, vbTab, " | "))
    FullText = textValue
End Function

Private Function AppendLine(ByVal current As String, ByVal extra As String) As String
    If Len(extra) = 0 Then
        AppendLine = current
        Exit Function
    End If
    If Len(current) = 0 Then
        AppendLine = extra
    Else
        AppendLine = current & vbCrLf & extra
    End If
End Function

Private Sub FitToText(ByVal textValue As String)
    Dim remain As String
    Dim part As String
    Dim mark As Long
    Dim lines As Long
    Dim longest As Long
    Dim wrapExtra As Long
    Dim width As Single
    Dim height As Single

    remain = textValue
    lines = 1
    longest = 12
    Do While Len(remain) > 0
        mark = InStr(remain, vbCrLf)
        If mark = 0 Then
            part = remain
            remain = ""
        Else
            part = Left$(remain, mark - 1)
            remain = mid$(remain, mark + 2)
            lines = lines + 1
        End If
        If Len(part) > longest Then
            longest = Len(part)
        End If
    Loop
    width = longest * 6.8 + 110
    If width < 420 Then
        width = 420
    End If
    If width > 860 Then
        width = 860
        wrapExtra = (longest * 7) \ 700
    End If
    height = (lines + wrapExtra) * 18 + 176
    If height < 250 Then
        height = 250
    End If
    If height > 560 Then
        height = 560
    End If
    Me.width = width
    Me.height = height
End Sub

Private Sub ArrangeControls()
    Dim textWidth As Single
    Dim textHeight As Single
    Dim buttonTop As Single

    If Me.InsideWidth < 180 Or Me.InsideHeight < 120 Then
        Exit Sub
    End If
    textWidth = Me.InsideWidth - 88
    If textWidth < 180 Then
        textWidth = 180
    End If
    If Len(mRoot) = 0 Then
        textHeight = SummaryHeight()
    Else
        textHeight = 20
    End If
    RootCaption.Left = 8
    RootCaption.Top = 6
    RootCaption.width = textWidth
    RootCaption.height = textHeight
    RootCaption.WordWrap = True
    RootCaption.BackStyle = 0
    RootCaption.Font.Name = "Calibri"
    RootCaption.Font.Size = ActiveFont()
    RootCaption.Font.Bold = True
    RootCaption.TextAlign = 1
    rootValue.Left = Me.InsideWidth - 74
    rootValue.Top = 8
    rootValue.width = 66
    rootValue.height = 52
    rootValue.BackStyle = 0
    rootValue.Font.Name = "Calibri"
    rootValue.Font.Size = ActiveFont() + 14
    rootValue.Font.Bold = True
    rootValue.TextAlign = 2
    PlaceFactGrid 8 + textHeight + 4
    PlaceLetterGrid 8 + textHeight + 8 + mFactRows * GridRowHeight()
    buttonTop = 8 + textHeight + 12 + (mFactRows + mGridRows) * GridRowHeight()
    PlaceGroups buttonTop
End Sub

Private Sub PlaceGroups(ByVal topPos As Single)
    HideOldButtons
    ActionsFrame.Visible = False
    CopyFrame.Visible = False
    ActionsOpen.Visible = True
    SettingsOpen.Visible = True
    PlaceButton ActionsOpen, 8, topPos
    PlaceButton SettingsOpen, 86, topPos
    ActionsOpen.width = 72
    SettingsOpen.width = 72
    ActionsOpen.Caption = "Actions"
    SettingsOpen.Caption = "Settings"
End Sub

Private Sub HideOldButtons()
    SignFlip.Visible = False
    ApplyOppos.Visible = False
    ReverseBtn.Visible = False
    ColorToggle.Visible = False
    FontDown.Visible = False
    FontUp.Visible = False
    ThemeCycle.Visible = False
    CopyNumber.Visible = False
    CopySum.Visible = False
    CopyStep.Visible = False
    CopyRoot.Visible = False
    CopyGauss.Visible = False
    CopyLetters.Visible = False
    CopyOppos.Visible = False
    CopyAll.Visible = False
End Sub


Private Function SummaryCaption() As String
    Dim textValue As String

    textValue = AppendLine(textValue, mSign)
    If Len(mNumber) > 0 Then
        textValue = AppendLine(textValue, "number " & mNumber)
    End If
    textValue = AppendLine(textValue, mSum)
    textValue = AppendLine(textValue, mSteps)
    If Len(mRoot) > 0 Then
        textValue = AppendLine(textValue, "root " & mRoot)
    End If
    textValue = AppendLine(textValue, mOppos)
    textValue = AppendLine(textValue, mGauss)
    SummaryCaption = textValue
End Function

Private Function SummaryHeight() As Single
    Dim lines As Long
    Dim remain As String
    Dim height As Single

    remain = RootCaption.Caption
    lines = 1
    Do While InStr(remain, vbCrLf) > 0
        lines = lines + 1
        remain = mid$(remain, InStr(remain, vbCrLf) + 2)
    Loop
    height = lines * 16 + 8
    If height < 48 Then
        height = 48
    End If
    If height > 120 Then
        height = 120
    End If
    SummaryHeight = height
End Function

Private Sub GrowForGrid()
    Dim needed As Single
    Dim colNeed As Single

    If mGridRows < 1 Then
        Exit Sub
    End If
    needed = SummaryHeight() + 12 + (mFactRows + mGridRows) * GridRowHeight() + 168
    If Me.InsideHeight < needed Then
        Me.height = Me.height + (needed - Me.InsideHeight)
    End If
    If mGridCols > 1 Then
        colNeed = 52 + (mGridCols - 1) * 78
        If Me.width < colNeed Then
            Me.width = colNeed
        End If
    End If
    If Me.width > 900 Then
        Me.width = 900
    End If
End Sub

Private Function FactSpec() As String
    Dim spec As String

    spec = AddFact(spec, "Num", mNumber)
    spec = AddFact(spec, "Sum", mSum)
    spec = AddFact(spec, "Step", mSteps)
    spec = AddFact(spec, "Root", mRoot)
    spec = AddFact(spec, "Gauss", mGauss)
    spec = AddFact(spec, "Oppos", Replace$(mOppos, vbCrLf, " / "))
    FactSpec = spec
End Function

Private Function AddFact(ByVal spec As String, ByVal labelText As String, ByVal value As String) As String
    If Len(value) = 0 Then
        AddFact = spec
        Exit Function
    End If
    If Len(spec) > 0 Then
        spec = spec & vbCrLf
    End If
    AddFact = spec & labelText & vbTab & value
End Function

Private Sub BuildFactGrid(ByVal spec As String)
    Dim rows() As String
    Dim cols() As String
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim lbl As MSForms.Label

    ClearNamedGrid "Fact_"
    mFactRows = 0
    If Len(spec) = 0 Then
        Exit Sub
    End If
    rows = Split(spec, vbCrLf)
    mFactRows = UBound(rows) - LBound(rows) + 1
    For rowIndex = LBound(rows) To UBound(rows)
        cols = Split(rows(rowIndex), vbTab)
        For colIndex = LBound(cols) To UBound(cols)
            Set lbl = Me.Controls.Add("Forms.Label.1", "Fact_" & CStr(rowIndex) & "_" & CStr(colIndex), True)
            lbl.Caption = cols(colIndex)
            lbl.Tag = CStr(rowIndex - LBound(rows)) & "," & CStr(colIndex - LBound(cols))
            lbl.WordWrap = True
        Next colIndex
    Next rowIndex
End Sub

Private Sub ClearNamedGrid(ByVal prefix As String)
    Dim index As Long

    For index = Me.Controls.count - 1 To 0 Step -1
        If Left$(Me.Controls(index).Name, Len(prefix)) = prefix Then
            Me.Controls.Remove index
        End If
    Next index
End Sub

Private Sub PlaceFactGrid(ByVal topPos As Single)
    Dim ctrl As Object
    Dim parts() As String
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim rowHeight As Single

    If mFactRows < 1 Then
        Exit Sub
    End If
    rowHeight = GridRowHeight()
    For Each ctrl In Me.Controls
        If Left$(ctrl.Name, 5) = "Fact_" Then
            parts = Split(ctrl.Tag, ",")
            rowIndex = CLng(parts(0))
            colIndex = CLng(parts(1))
            ctrl.Top = topPos + rowIndex * rowHeight
            ctrl.height = rowHeight - 2
            ctrl.Font.Name = "Calibri"
            ctrl.Font.Size = ActiveFont()
            ctrl.Font.Bold = (colIndex = 0)
            StyleGridCell ctrl, rowIndex, colIndex
            If colIndex = 0 Then
                ctrl.Left = 8
                ctrl.width = 52
                ctrl.TextAlign = 1
            Else
                ctrl.Left = 60
                ctrl.width = Me.InsideWidth - 136
                If ctrl.width < 120 Then
                    ctrl.width = 120
                End If
                ctrl.TextAlign = 1
            End If
        End If
    Next ctrl
End Sub

Private Sub BuildLetterGrid(ByVal spec As String)
    Dim rows() As String
    Dim cols() As String
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim lbl As MSForms.Label

    ClearLetterGrid
    mGridRows = 0
    mGridCols = 0
    If Len(spec) = 0 Then
        Exit Sub
    End If
    rows = Split(spec, vbCrLf)
    mGridRows = UBound(rows) - LBound(rows) + 1
    For rowIndex = LBound(rows) To UBound(rows)
        cols = Split(rows(rowIndex), vbTab)
        If UBound(cols) - LBound(cols) + 1 > mGridCols Then
            mGridCols = UBound(cols) - LBound(cols) + 1
        End If
        For colIndex = LBound(cols) To UBound(cols)
            Set lbl = Me.Controls.Add("Forms.Label.1", "Grid_" & CStr(rowIndex) & "_" & CStr(colIndex), True)
            lbl.Caption = cols(colIndex)
            lbl.Tag = CStr(rowIndex - LBound(rows)) & "," & CStr(colIndex - LBound(cols))
            lbl.BackStyle = 0
            lbl.Font.Name = "Calibri"
            lbl.Font.Size = 11
        Next colIndex
    Next rowIndex
End Sub

Private Sub ClearLetterGrid()
    Dim index As Long

    For index = Me.Controls.count - 1 To 0 Step -1
        If Left$(Me.Controls(index).Name, 5) = "Grid_" Then
            Me.Controls.Remove index
        End If
    Next index
End Sub

Private Sub PlaceLetterGrid(ByVal topPos As Single)
    Dim ctrl As Object
    Dim parts() As String
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim colWidth As Single
    Dim labelWidth As Single
    Dim rowHeight As Single

    If mGridRows < 1 Or mGridCols < 1 Then
        Exit Sub
    End If
    labelWidth = 36
    rowHeight = GridRowHeight()
    colWidth = 72
    If mGridCols > 1 Then
        colWidth = (Me.InsideWidth - labelWidth - 16) / (mGridCols - 1)
    End If
    If colWidth < 56 Then
        colWidth = 56
    End If
    If colWidth > 140 Then
        colWidth = 140
    End If
    For Each ctrl In Me.Controls
        If Left$(ctrl.Name, 5) = "Grid_" Then
            parts = Split(ctrl.Tag, ",")
            rowIndex = CLng(parts(0))
            colIndex = CLng(parts(1))
            ctrl.Top = topPos + rowIndex * rowHeight
            ctrl.height = rowHeight - 2
            ctrl.Font.Name = "Calibri"
            ctrl.Font.Size = ActiveFont()
            ctrl.Font.Bold = (rowIndex = 0 Or colIndex = 0)
            StyleGridCell ctrl, rowIndex, colIndex
            If colIndex = 0 Then
                ctrl.Left = 8
                ctrl.width = labelWidth
                ctrl.TextAlign = 1
            Else
                ctrl.Left = 8 + labelWidth + (colIndex - 1) * colWidth
                ctrl.width = colWidth - 2
                ctrl.TextAlign = 2
            End If
        End If
    Next ctrl
End Sub

Private Function GridRowHeight() As Single
    GridRowHeight = ActiveFont() + 12
    If GridRowHeight < 22 Then
        GridRowHeight = 22
    End If
End Function

Private Function ActiveFont() As Long
    If mFontSize < 10 Or mFontSize > 18 Then
        ActiveFont = 12
    Else
        ActiveFont = mFontSize
    End If
End Function

Private Sub StyleGridCell(ByVal ctrl As Object, ByVal rowIndex As Long, ByVal colIndex As Long)
    ctrl.BorderStyle = 1
    ctrl.BorderColor = ThemeLine()
    ctrl.BackStyle = 1
    If rowIndex = 0 Or colIndex = 0 Then
        ctrl.backColor = ThemeHeader()
    Else
        ctrl.backColor = ThemeCell()
    End If
    ctrl.ForeColor = ThemeInk()
End Sub

Private Sub PlaceButton(ByVal button As MSForms.CommandButton, ByVal leftPos As Single, ByVal topPos As Single)
    button.Left = leftPos
    button.Top = topPos
    button.width = 74
    button.height = 22
    button.Font.Name = "Calibri"
    button.Font.Size = 9
    button.TakeFocusOnClick = False
End Sub

Private Sub EnableResize()
    Dim hwnd As LongPtr
    Dim style As LongPtr

    hwnd = FindWindow("ThunderDFrame", Me.Caption)
    If hwnd = 0 Then
        Exit Sub
    End If
    style = GetWindowLongPtr(hwnd, GWL_STYLE)
    style = style Or WS_THICKFRAME Or WS_MAXIMIZEBOX
    SetWindowLongPtr hwnd, GWL_STYLE, style
    DrawMenuBar hwnd
End Sub

Private Sub CopyText(ByVal textValue As String, ByVal which As String)
    If Len(textValue) = 0 Then
        Application.StatusBar = "Nothing to copy"
        DigitBoard.ReturnFocusToSheet
        Exit Sub
    End If
    If Not DigitBoard.PutClipboard(textValue) Then
        Application.StatusBar = "Could not copy"
        DigitBoard.ReturnFocusToSheet
        Exit Sub
    End If
    Application.StatusBar = "Copied " & which
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub CopySum_Click()
    CopyPiece "sum"
End Sub

Private Sub CopyStep_Click()
    CopyPiece "step"
End Sub

Private Sub CopyRoot_Click()
    CopyPiece "root"
End Sub

Private Sub CopyOppos_Click()
    CopyPiece "oppos"
End Sub

Private Sub CopyNumber_Click()
    CopyPiece "number"
End Sub

Private Sub CopyGauss_Click()
    CopyPiece "gauss"
End Sub

Private Sub CopyLetters_Click()
    CopyPiece "letters"
End Sub

Private Sub SignFlip_Click()
    DigitBoard.ToggleSign
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub ApplyOppos_Click()
    DigitBoard.ToggleOppos
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub ReverseBtn_Click()
    DigitBoard.ReverseDigits
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub CopyAll_Click()
    CopyPiece "all"
End Sub

Private Sub ColorToggle_Click()
    DigitBoard.ToggleDigitColors
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDelete Or KeyCode = vbKeyBack Then
        DigitBoard.ClearSelected
        KeyCode = 0
    End If
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "Digital root"
    LoadSettings
    ApplyTheme
    mReady = True
    SetColorMode False
    ApplyFacts "", ""
End Sub

Private Sub FontDown_Click()
    ChangeFont -1
End Sub

Private Sub FontUp_Click()
    ChangeFont 1
End Sub

Private Sub ThemeCycle_Click()
    mTheme = (mTheme + 1) Mod 4
    SaveSetting "AmnroTheme", CStr(mTheme)
    ApplyTheme
    ArrangeControls
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub ChangeFont(ByVal delta As Long)
    mFontSize = ActiveFont() + delta
    If mFontSize < 10 Then
        mFontSize = 10
    End If
    If mFontSize > 18 Then
        mFontSize = 18
    End If
    SaveSetting "AmnroFont", CStr(mFontSize)
    ApplyTheme
    ArrangeControls
    DigitBoard.ReturnFocusToSheet
End Sub

Private Sub LoadSettings()
    mFontSize = CLng(ReadSetting("AmnroFont", "12"))
    mTheme = CLng(ReadSetting("AmnroTheme", "0"))
    If mFontSize < 10 Or mFontSize > 18 Then
        mFontSize = 12
    End If
    If mTheme < 0 Or mTheme > 3 Then
        mTheme = 0
    End If
End Sub

Private Function ReadSetting(ByVal propName As String, ByVal defaultValue As String) As String
    Dim prop As Object

    ReadSetting = defaultValue
    On Error GoTo MissingSetting
    For Each prop In ThisWorkbook.CustomDocumentProperties
        If StrComp(prop.Name, propName, vbTextCompare) = 0 Then
            ReadSetting = CStr(prop.value)
            Exit Function
        End If
    Next prop
    Exit Function
MissingSetting:
    ReadSetting = defaultValue
End Function

Private Sub SaveSetting(ByVal propName As String, ByVal propValue As String)
    Dim prop As Object
    Dim found As Boolean

    On Error GoTo SaveFailed
    For Each prop In ThisWorkbook.CustomDocumentProperties
        If StrComp(prop.Name, propName, vbTextCompare) = 0 Then
            prop.value = propValue
            found = True
            Exit For
        End If
    Next prop
    If Not found Then
        ThisWorkbook.CustomDocumentProperties.Add propName, False, 4, propValue
    End If
    Exit Sub
SaveFailed:
End Sub

Private Sub ApplyTheme()
    Me.backColor = ThemePage()
    RootCaption.ForeColor = ThemeInk()
    RootCaption.Font.Size = ActiveFont()
    rootValue.ForeColor = ThemeInk()
    rootValue.Font.Size = ActiveFont() + 14
    If Not ThemeCycle Is Nothing Then
        ThemeCycle.Caption = ThemeName()
    End If
End Sub

Private Function ThemeName() As String
    Select Case mTheme
        Case 1
            ThemeName = "Paper"
        Case 2
            ThemeName = "Ink"
        Case 3
            ThemeName = "Night"
        Case Else
            ThemeName = "Gold"
    End Select
End Function

Private Function ThemePage() As Long
    Select Case mTheme
        Case 1
            ThemePage = RGB(247, 244, 239)
        Case 2
            ThemePage = RGB(28, 40, 56)
        Case 3
            ThemePage = RGB(18, 20, 26)
        Case Else
            ThemePage = RGB(255, 214, 102)
    End Select
End Function

Private Function ThemeInk() As Long
    If mTheme >= 2 Then
        ThemeInk = RGB(244, 241, 234)
    Else
        ThemeInk = RGB(28, 32, 38)
    End If
End Function

Private Function ThemeCell() As Long
    Select Case mTheme
        Case 1
            ThemeCell = RGB(255, 255, 255)
        Case 2
            ThemeCell = RGB(36, 48, 68)
        Case 3
            ThemeCell = RGB(28, 32, 48)
        Case Else
            ThemeCell = RGB(255, 248, 230)
    End Select
End Function

Private Function ThemeHeader() As Long
    Select Case mTheme
        Case 1
            ThemeHeader = RGB(239, 232, 220)
        Case 2
            ThemeHeader = RGB(44, 60, 82)
        Case 3
            ThemeHeader = RGB(36, 40, 56)
        Case Else
            ThemeHeader = RGB(247, 231, 176)
    End Select
End Function

Private Function ThemeLine() As Long
    Select Case mTheme
        Case 1
            ThemeLine = RGB(176, 164, 148)
        Case 2
            ThemeLine = RGB(138, 160, 184)
        Case 3
            ThemeLine = RGB(106, 122, 144)
        Case Else
            ThemeLine = RGB(36, 52, 71)
    End Select
End Function

Public Sub AdjustFont(ByVal delta As Long)
    ChangeFont delta
End Sub

Public Sub CycleTheme()
    ThemeCycle_Click
End Sub

Public Function ThemeCaption() As String
    ThemeCaption = ThemeName()
End Function

Public Function FontCaption() As Long
    FontCaption = ActiveFont()
End Function

Private Sub ActionsOpen_Click()
    ActionsMenu.Show vbModeless
End Sub

Private Sub SettingsOpen_Click()
    SettingsPopup.Show vbModeless
    SettingsPopup.RefreshView
End Sub

Private Sub UserForm_Activate()
    EnableResize
End Sub

Private Sub UserForm_Resize()
    If Not mReady Then
        Exit Sub
    End If
    ArrangeControls
End Sub

Private Sub PlaceOverlay()
    Me.StartUpPosition = 0
    If Application.width > Me.width + 40 Then
        Me.Left = Application.Left + Application.width - Me.width - 28
    Else
        Me.Left = Application.Left + 12
    End If
    If Me.Left < 8 Then
        Me.Left = 8
    End If
    Me.Top = Application.Top + 54
End Sub
