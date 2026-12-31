Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal target As Range)
    Dim ws As Worksheet

    If Sh Is Nothing Then
        Exit Sub
    End If
    If target Is Nothing Then
        Exit Sub
    End If
    If TypeName(Sh) <> "Worksheet" Then
        Exit Sub
    End If
    Set ws = Sh
    DigitBoard.DropTintCells ws, target
    DigitBoard.PruneJoinGroups
    DigitBoard.ExpandHash ws, target
    DigitBoard.ClearEmptied ws, target
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal target As Range)
    Dim ws As Worksheet

    If Sh Is Nothing Then
        Exit Sub
    End If
    If target Is Nothing Then
        Exit Sub
    End If
    If TypeName(Sh) <> "Worksheet" Then
        Exit Sub
    End If
    Set ws = Sh
    DigitBoard.ShowSelectionRoot ws, target
End Sub

Private Sub Workbook_Open()
    DigitBoard.EnsureIntelliSense
    DigitBoard.InstallCellMenu
    DigitBoard.DescribeSteps
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    DigitBoard.RestoreTint
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    DigitBoard.RestoreTint
    DigitBoard.RemoveOverlayKey
    DigitBoard.RemoveCellMenu
    DigitBoard.HideRootOverlay
End Sub
