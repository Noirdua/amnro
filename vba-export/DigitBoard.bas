Attribute VB_Name = "DigitBoard"
Option Explicit

Private mDigitColors As Boolean
Private mRootTint As Boolean
Private mLetterTint As Boolean
Private mLetterLevel As Long
Private mTintSheet As String
Private mTintAddrs() As String
Private mTintFormulas() As Variant
Private mTintNumFmt() As String
Private mTintBack() As Long
Private mTintFont() As Long
Private mTintCount As Long
Private mStartSheet As String
Private mStartAddr As String
Private mOverlayOn As Boolean
Private Const JOIN_SHEET As String = "_JoinGroups"
Private mJoinBatchOn As Boolean
Private mJoinBatch As Collection
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function lstrcpyW Lib "kernel32" (ByVal lpString1 As LongPtr, ByVal lpString2 As LongPtr) As LongPtr
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Const CF_UNICODETEXT As Long = 13
Private Const GMEM_MOVEABLE As Long = &H2
Private mPieceNumber As String
Private mPieceSum As String
Private mPieceStep As String
Private mPieceRoot As String
Private mPieceOppos As String
Private mPieceGauss As String
Private mPieceLetters As String
Private mPieceLettersFull As String
Public Const SQUARE_PX As Long = 90
Public Const DIGIT_FONT As Long = 45
Public Const BOARD_SIZE As Long = 99
Public Const DIGIT_COLS As Long = BOARD_SIZE
Public Const BOARD_ROWS As Long = BOARD_SIZE
Private Const SPARSE_SCAN_LIMIT As Long = 100
Public Const FIRST_DIGIT_COL As Long = 2
Public Const MENU_COL As Long = 3
Public Const FIRST_BOARD_ROW As Long = 3

Private Const PAGE_R As Long = 243
Private Const PAGE_G As Long = 239
Private Const PAGE_B As Long = 232
Private Const INK_R As Long = 28
Private Const INK_G As Long = 32
Private Const INK_B As Long = 38

Private Function BoardSheetNames() As Variant
    BoardSheetNames = Array("Board 1", "Board 2", "Board 3", "Board 4")
End Function

Private Function IsBoardSheet(ByVal ws As Worksheet) As Boolean
    Dim names As Variant
    Dim i As Long

    If ws Is Nothing Then Exit Function
    names = BoardSheetNames()
    For i = LBound(names) To UBound(names)
        If StrComp(ws.Name, CStr(names(i)), vbTextCompare) = 0 Then
            IsBoardSheet = True
            Exit Function
        End If
    Next i
End Function

Private Function BoardMaxRow() As Long
    BoardMaxRow = FIRST_BOARD_ROW + BOARD_ROWS - 1
End Function

Private Function BoardMaxCol() As Long
    BoardMaxCol = FIRST_DIGIT_COL + DIGIT_COLS - 1
End Function

Public Function BoardRange(ByVal ws As Worksheet) As Range
    Set BoardRange = ws.Range(ws.Cells(FIRST_BOARD_ROW, FIRST_DIGIT_COL), ws.Cells(BoardMaxRow(), BoardMaxCol()))
End Function

Public Function BoardContains(ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Boolean
    BoardContains = (r1 >= FIRST_BOARD_ROW And r2 <= BoardMaxRow() And c1 >= FIRST_DIGIT_COL And c2 <= BoardMaxCol())
End Function

Public Function BoardAddress() As String
    BoardAddress = BoardRange(ThisWorkbook.Worksheets(1)).Address(False, False)
End Function

Public Function BoardDescription() As String
    BoardDescription = CStr(DIGIT_COLS) & "x" & CStr(BOARD_ROWS) & " board (" & BoardAddress() & ")"
End Function

Private Function BoardSelectionLimit() As Long
    BoardSelectionLimit = BOARD_ROWS * DIGIT_COLS
End Function

Private Function ConfirmWriteBounds(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, ByVal actionName As String, Optional ByVal excludeRange As Range = Nothing) As Boolean
    Dim targetRange As Range
    Dim cell As Range
    Dim occupied As Range
    Dim hasData As Boolean

    If r1 < 1 Or c1 < 1 Or r2 > ws.Rows.Count Or c2 > ws.Columns.Count Then
        MsgBox actionName & " would exceed worksheet bounds.", vbExclamation, actionName
        Exit Function
    End If
    If IsBoardSheet(ws) Then
        If Not BoardContains(r1, c1, r2, c2) Then
            If actionName = "Write Steps" Then
                MsgBox actionName & " would extend past the " & BoardDescription() & "." & vbCrLf & vbCrLf & _
                       "Start: " & ws.Cells(r1, c1).Address(False, False) & vbCrLf & _
                       "Needed: " & CStr(c2 - c1 + 1) & " columns x " & CStr(r2 - r1 + 1) & " rows" & vbCrLf & _
                       "Last cell: " & ws.Cells(r2, c2).Address(False, False), vbExclamation, actionName
            Else
                MsgBox actionName & " would extend past the " & BoardDescription() & ".", vbExclamation, actionName
            End If
            Exit Function
        End If
    End If
    Set targetRange = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
    Set occupied = PopulatedCells(targetRange)
    If Not occupied Is Nothing Then
        For Each cell In occupied.Cells
            If Not excludeRange Is Nothing Then
                If Not Intersect(cell, excludeRange) Is Nothing Then
                    GoTo NextCheck
                End If
            End If
            If IsError(cell.Value) Then
                hasData = True
                Exit For
            ElseIf Not IsEmpty(cell.Value) Then
                If Len(Trim$(CStr(cell.Value))) > 0 Then
                    hasData = True
                    Exit For
                End If
            End If
NextCheck:
        Next cell
    End If
    If hasData Then
        If MsgBox("Overwrite existing cells in " & targetRange.Address(False, False) & "?", vbYesNo + vbExclamation, actionName) <> vbYes Then
            Exit Function
        End If
    End If
    ConfirmWriteBounds = True
End Function

Public Sub ExpandGrid()
    Dim names As Variant
    Dim index As Long
    Dim ws As Worksheet
    Dim widthChars As Double
    Dim eventsWere As Boolean
    Dim screenWere As Boolean

    names = BoardSheetNames()
    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    widthChars = WidthCharsForPoints(ThisWorkbook.Worksheets("Board 1"), CDbl(SQUARE_PX) * 72# / 96#)
    For index = LBound(names) To UBound(names)
        Set ws = ThisWorkbook.Worksheets(CStr(names(index)))
        ApplyColumnSizes ws, widthChars
        ApplyBoardRows ws
        ExtendTitle ws
        PaintBackdrop ws
        PaintMissingSquares ws
        If ws.Cells.FormatConditions.Count > 0 Then
            ApplyBoardDigitCF ws, True
        End If
        HideChrome ws
    Next index
Cleanup:
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub
Private Sub PaintBackdrop(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim lastCol As Long

    lastRow = BoardMaxRow() + 6
    lastCol = BoardMaxCol() + 4
    PaintPageBlock ws.Range(ws.Cells(1, 1), ws.Cells(FIRST_BOARD_ROW - 1, lastCol))
    PaintPageBlock ws.Range(ws.Cells(BoardMaxRow() + 1, 1), ws.Cells(lastRow, lastCol))
    PaintPageBlock ws.Range(ws.Cells(FIRST_BOARD_ROW, 1), ws.Cells(BoardMaxRow(), FIRST_DIGIT_COL - 1))
    PaintPageBlock ws.Range(ws.Cells(FIRST_BOARD_ROW, BoardMaxCol() + 1), ws.Cells(BoardMaxRow(), lastCol))
End Sub

Private Sub PaintPageBlock(ByVal block As Range)
    With block
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(PAGE_R, PAGE_G, PAGE_B)
        .Borders.LineStyle = xlNone
    End With
End Sub



Private Sub ExtendTitle(ByVal ws As Worksheet)
    Dim titleText As String

    titleText = CStr(ws.cells(1, FIRST_DIGIT_COL).value)
    If ws.Range("B1").MergeCells Then
        ws.Range("B1").MergeArea.UnMerge
    End If
    ws.Range(ws.cells(1, FIRST_DIGIT_COL), ws.cells(1, UnitsCol())).Merge
    ws.cells(1, FIRST_DIGIT_COL).value = titleText
End Sub

Private Sub PaintMissingSquares(ByVal ws As Worksheet)
    Dim grid As Range

    Set grid = ws.Range(ws.Cells(FIRST_BOARD_ROW, FIRST_DIGIT_COL), ws.Cells(BoardMaxRow(), BoardMaxCol()))
    StyleBlankCells grid, False
End Sub

' Style empty cells in contiguous horizontal runs using one bulk read per area.
' exactEmpty preserves non-empty whitespace, matching the Delete event handler.
Private Sub StyleBlankCells(ByVal scan As Range, ByVal exactEmpty As Boolean)
    Dim ws As Worksheet
    Dim area As Range
    Dim vals As Variant
    Dim formulas As Variant
    Dim r As Long
    Dim c As Long
    Dim nr As Long
    Dim nc As Long
    Dim runStart As Long
    Dim blank As Boolean
    Dim v As Variant
    Dim f As Variant

    If scan Is Nothing Then Exit Sub
    Set ws = scan.Worksheet
    For Each area In scan.Areas
        nr = area.Rows.Count
        nc = area.Columns.Count
        vals = area.Value2
        formulas = area.Formula
        runStart = 0
        For r = 1 To nr
            runStart = 0
            For c = 1 To nc + 1
                blank = False
                If c <= nc Then
                    If IsArray(vals) Then
                        v = vals(r, c)
                        f = formulas(r, c)
                    Else
                        v = vals
                        f = formulas
                    End If
                    If exactEmpty Then
                        blank = IsEmpty(v)
                    Else
                        blank = Not HasScanValue(v)
                    End If
                    If blank Then
                        If VarType(f) = vbString Then
                            If Left$(CStr(f), 1) = "=" Then blank = False
                        End If
                    End If
                End If
                If blank Then
                    If runStart = 0 Then runStart = c
                ElseIf runStart > 0 Then
                    StyleUnmergedRun ws.Range(ws.Cells(area.Row + r - 1, area.Column + runStart - 1), ws.Cells(area.Row + r - 1, area.Column + c - 2))
                    runStart = 0
                End If
            Next c
        Next r
    Next area
End Sub

Private Sub StyleUnmergedRun(ByVal block As Range)
    Dim cell As Range
    Dim merged As Variant

    merged = block.MergeCells
    If Not IsNull(merged) Then
        If Not CBool(merged) Then
            StyleEmptySquare block
            Exit Sub
        End If
    End If
    For Each cell In block.Cells
        If Not CBool(cell.MergeCells) Then StyleEmptySquare cell
    Next cell
End Sub

Public Sub SetupBoards()
    Dim book As Workbook
    Dim menuSheet As Worksheet
    Dim board1 As Worksheet
    Dim board2 As Worksheet
    Dim board3 As Worksheet
    Dim board4 As Worksheet
    Dim widthChars As Double
    Dim eventsWere As Boolean
    Dim screenWere As Boolean

    If MsgBox("Reset Menu and Board 1..Board 4 canvases? Existing board contents will be cleared.", vbYesNo + vbExclamation, "Setup Boards") <> vbYes Then
        Exit Sub
    End If

    Set book = ThisWorkbook
    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set menuSheet = EnsureSheet(book, "Menu")
    widthChars = WidthCharsForPoints(menuSheet, CDbl(SQUARE_PX) * 72# / 96#)

    SetupMenu menuSheet, widthChars
    Set board1 = EnsureSheet(book, "Board 1")
    Set board2 = EnsureSheet(book, "Board 2")
    Set board3 = EnsureSheet(book, "Board 3")
    Set board4 = EnsureSheet(book, "Board 4")

    SetupProblemSheet board1, "Board 1", widthChars, RGB(46, 125, 90)
    SetupProblemSheet board2, "Board 2", widthChars, RGB(176, 78, 48)
    SetupProblemSheet board3, "Board 3", widthChars, RGB(47, 95, 152)
    SetupProblemSheet board4, "Board 4", widthChars, RGB(122, 82, 150)

    menuSheet.Move Before:=book.Worksheets(1)
    board1.Move After:=menuSheet
    board2.Move After:=board1
    board3.Move After:=board2
    board4.Move After:=board3

    menuSheet.Activate
    menuSheet.Range("A1").Select
Cleanup:
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Public Sub PlaceNumber(ByVal sheetName As String, ByVal gridRow As Long, ByVal numberText As String, ByVal role As String)
    Dim ws As Worksheet
    Dim fillColor As Long
    Dim edgeColor As Long

    Set ws = FindSheet(ThisWorkbook, sheetName)
    If ws Is Nothing Then
        Exit Sub
    End If
    If gridRow < 1 Or gridRow > BOARD_ROWS Then
        Exit Sub
    End If
    If Len(numberText) = 0 Or Len(numberText) > DIGIT_COLS Then
        Exit Sub
    End If
    If IsBoardSheet(ws) Then
        If Not BoardContains(SheetRow(gridRow), UnitsCol() - Len(numberText) + 1, SheetRow(gridRow), UnitsCol()) Then Exit Sub
    End If

    ResetDigitRow ws, SheetRow(gridRow)
    If role = "answer" Then
        fillColor = RGB(226, 240, 226)
        edgeColor = RGB(46, 107, 62)
    Else
        fillColor = RGB(255, 248, 230)
        edgeColor = RGB(36, 52, 71)
    End If
    PlaceToken ws, SheetRow(gridRow), UnitsCol() - Len(numberText) + 1, numberText, fillColor, RGB(INK_R, INK_G, INK_B), edgeColor
End Sub

Public Sub ClearBoard(ByVal sheetName As String)
    Dim ws As Worksheet

    Set ws = FindSheet(ThisWorkbook, sheetName)
    If ws Is Nothing Then
        Exit Sub
    End If
    PaintEmptyGrid ws
End Sub

Public Sub ExpandHash(ByVal ws As Worksheet, ByVal target As Range)
    Dim textValue As String
    Dim width As Long
    Dim startCol As Long
    Dim index As Long
    Dim eventsWere As Boolean
    Dim squareChars As Double
    Dim pts As Double

    If target Is Nothing Then Exit Sub
    If target.Cells.CountLarge <> 1 Then Exit Sub
    If target.MergeCells Then Exit Sub
    If IsError(target.Value) Then Exit Sub

    If PromoteStoredFormula(target) Then Exit Sub
    If IsLiveFormula(target) Then Exit Sub
    textValue = ExpandableText(target.Value)
    width = Len(textValue)
    If width < 2 Then Exit Sub
    If width > DIGIT_COLS Then
        If IsBoardSheet(ws) Then
            MsgBox "Expand would extend past the " & BoardDescription() & ".", vbExclamation, "Expand"
        End If
        Exit Sub
    End If

    RestoreTint
    startCol = target.Column
    If Not ConfirmWriteBounds(ws, target.Row, startCol, target.Row, startCol + width - 1, "Expand", target) Then
        Exit Sub
    End If

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    pts = CDbl(SQUARE_PX) * 72# / 96#
    If ws.Rows(target.Row).RowHeight < pts Then
        ws.Rows(target.Row).RowHeight = pts
    End If
    squareChars = ws.Columns(FIRST_DIGIT_COL).ColumnWidth
    For index = startCol To startCol + width - 1
        If ws.Columns(index).ColumnWidth < squareChars Then
            ws.Columns(index).ColumnWidth = squareChars
        End If
    Next index
    PlaceToken ws, target.Row, startCol, textValue, RGB(255, 248, 230), RGB(INK_R, INK_G, INK_B), RGB(36, 52, 71)
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, ws.Range(ws.Cells(target.Row, startCol), ws.Cells(target.Row, startCol + width - 1))
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Function PromoteStoredFormula(ByVal cell As Range) As Boolean
    Dim textValue As String
    Dim eventsWere As Boolean

    On Error Resume Next
    If cell.HasFormula Then
        Exit Function
    End If
    On Error GoTo 0
    If IsError(cell.value) Then
        Exit Function
    End If
    If VarType(cell.value) <> vbString Then
        Exit Function
    End If
    textValue = Trim$(CStr(cell.value))
    If Left$(textValue, 1) <> "=" Then
        Exit Function
    End If
    eventsWere = Application.EnableEvents
    Application.EnableEvents = False
    cell.numberFormat = "General"
    cell.Font.Name = "Calibri"
    cell.Font.Size = DIGIT_FONT
    cell.Font.Bold = False
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment = xlCenter
    cell.Formula2 = textValue
    FormatResult cell
    Application.EnableEvents = eventsWere
    PromoteStoredFormula = True
End Function
Private Sub FormatResult(ByVal cell As Range)
    Dim block As Range
    Dim pts As Double
    Dim numberFormat As String

    On Error Resume Next
    Set block = cell.Worksheet.Range(cell.Address(False, False) & "#")
    On Error GoTo 0
    If block Is Nothing Then
        Set block = cell
    End If
    pts = CDbl(SQUARE_PX) * 72# / 96#
    block.Font.Name = "Calibri"
    block.Font.Size = DIGIT_FONT
    block.Font.Bold = False
    block.HorizontalAlignment = xlCenter
    block.VerticalAlignment = xlCenter
    block.rowHeight = pts
    If FormulaWantsSplit(cell) Then
        numberFormat = "0"
    Else
        numberFormat = "00"
    End If
    block.numberFormat = numberFormat
End Sub

Private Function FormulaWantsSplit(ByVal cell As Range) As Boolean
    Dim textValue As String
    Dim parts() As String
    Dim splitIdx As Long

    textValue = cell.Formula
    If InStr(textValue, ",") = 0 Then Exit Function
    parts = Split(textValue, ",")
    If InStr(1, UCase$(textValue), "TIMESSTEPS(") > 0 Then
        splitIdx = 5
    Else
        splitIdx = 6
    End If
    If UBound(parts) < splitIdx Then Exit Function
    FormulaWantsSplit = (InStr(1, UCase$(parts(splitIdx)), "TRUE") > 0)
End Function


Private Function IsLiveFormula(ByVal cell As Range) As Boolean
    Dim parent As Range

    On Error Resume Next
    If cell.HasFormula Then
        IsLiveFormula = True
        Exit Function
    End If
    Set parent = cell.SpillParent
    If Not parent Is Nothing Then
        IsLiveFormula = True
    End If
End Function

Private Function ExpandableText(ByVal raw As Variant) As String
    Dim textValue As String

    If IsError(raw) Then
        Exit Function
    End If
    If VarType(raw) = vbString Then
        textValue = Trim$(CStr(raw))
    ElseIf IsNumeric(raw) Then
        textValue = Trim$(Str$(raw))
    Else
        Exit Function
    End If
    If IsHashRun(textValue) Or IsNumberRun(textValue) Then
        ExpandableText = textValue
    End If
End Function

Private Function IsHashRun(ByVal textValue As String) As Boolean
    Dim index As Long

    If Len(textValue) < 2 Then
        Exit Function
    End If
    For index = 1 To Len(textValue)
        If mid$(textValue, index, 1) <> "#" Then
            Exit Function
        End If
    Next index
    IsHashRun = True
End Function

Private Function IsNumberRun(ByVal textValue As String) As Boolean
    Dim index As Long
    Dim ch As String
    Dim seenDigit As Boolean
    Dim seenDot As Boolean
    Dim pos As Long

    If Len(textValue) < 2 Then
        Exit Function
    End If
    pos = 1
    ch = mid$(textValue, 1, 1)
    If ch = "+" Or ch = "-" Then
        pos = 2
    End If
    If pos > Len(textValue) Then
        Exit Function
    End If
    For index = pos To Len(textValue)
        ch = mid$(textValue, index, 1)
        If ch = "." Then
            If seenDot Or Not seenDigit Then
                Exit Function
            End If
            seenDot = True
        ElseIf ch >= "0" And ch <= "9" Then
            seenDigit = True
        Else
            Exit Function
        End If
    Next index
    If Not seenDigit Then
        Exit Function
    End If
    If seenDot Then
        If Right$(textValue, 1) = "." Then
            Exit Function
        End If
    End If
    IsNumberRun = True
End Function
Public Sub ShowSelectionRoot(ByVal ws As Worksheet, ByVal target As Range)
    Dim scan As Range
    Dim digits As String
    Dim digitSum As Long
    Dim signedSumStr As String
    Dim hasDecimal As Boolean
    Dim signedSumDbl As Double
    Dim rootText As String
    Dim sumLine As String
    Dim steps As String
    Dim opposLine As String
    Dim signLine As String
    Dim numberText As String
    Dim gaussLine As String
    Dim letterLine As String
    Dim letterLineFull As String
    Dim tokens() As String
    Dim tokJoined() As Boolean
    Dim count As Long
    Dim rootValue As Long
    Dim digitSumLine As String
    Dim factIndex As Long
    Dim hasJoined As Boolean
    Dim wholeTotal As String
    Dim productLine As String

    If ws Is Nothing Then Exit Sub
    If target Is Nothing Then Exit Sub

    rootText = ""
    sumLine = ""
    steps = ""
    opposLine = ""
    signLine = ""
    numberText = ""
    gaussLine = ""
    letterLine = ""
    letterLineFull = ""
    digitSum = 0

    If mRootTint Or mLetterTint Then
        RestoreTint
    End If
    PruneJoinGroups

    Set scan = Intersect(target, ws.UsedRange)
    If Not scan Is Nothing Then Set scan = PopulatedCells(scan)
    If Not scan Is Nothing Then
        ' The whole joined group (and its sign) is read, so tint covers it too.
        Set scan = ExpandJoinedRange(scan, True)
        CollectTokensJoined scan, tokens, tokJoined, count
        If count > 0 Then
            digits = AbsDigitsTokens(tokens, count)
            digitSumLine = JoinDigits(digits, digitSum)
            signedSumStr = SignedSumTokens(tokens, count, hasDecimal, signedSumDbl)
            For factIndex = 1 To count
                If tokJoined(factIndex) Then hasJoined = True
            Next factIndex

            If hasJoined Then
                wholeTotal = AmnroModel.WholeSum(tokens, count)
                sumLine = AmnroModel.WholeArithmeticLine(tokens, count, productLine)
                If Len(productLine) > 0 Then sumLine = sumLine & " | " & productLine
                sumLine = sumLine & " | digit sum " & digitSumLine
                If AmnroModel.IsSignedIntString(wholeTotal) Then
                    If Left$(wholeTotal, 1) = "-" Then
                        rootValue = CLng(AmnroModel.DRootSigned(wholeTotal))
                        rootText = CStr(AmnroModel.DRootSignedText(wholeTotal))
                    Else
                        rootValue = CLng(AmnroModel.DRoot(wholeTotal))
                        rootText = CStr(rootValue)
                    End If
                ElseIf digitSum >= 0 Then
                    rootValue = CLng(AmnroModel.DRoot(digitSum))
                    rootText = CStr(rootValue)
                End If
                If AmnroModel.IsSignedIntString(wholeTotal) Then
                    If Left$(wholeTotal, 1) <> "-" Then
                        ' Keep the existing digit reduction as secondary information.
                        If digitSum > 9 Then steps = "digit reduction" & vbCrLf & ReductionSteps(digitSum)
                    ElseIf digitSum > 9 Then
                        steps = "digit reduction" & vbCrLf & ReductionSteps(digitSum)
                    End If
                ElseIf digitSum > 9 Then
                    steps = "digit reduction" & vbCrLf & ReductionSteps(digitSum)
                End If
            ElseIf hasDecimal Then
                sumLine = "digits " & digitSumLine & " | signed " & CStr(signedSumDbl)
                If digitSum > 9 Then steps = ReductionSteps(digitSum)
                If signedSumDbl < 0 And AmnroModel.IsWholeNumber(signedSumDbl) Then
                    rootValue = CLng(AmnroModel.DRootSigned(signedSumDbl))
                    rootText = CStr(AmnroModel.DRootSignedText(signedSumDbl))
                Else
                    rootValue = CLng(AmnroModel.DRoot(digitSum))
                    rootText = CStr(rootValue)
                End If
            Else
                If Left$(signedSumStr, 1) = "-" Then
                    sumLine = "digits " & digitSumLine & " | signed " & signedSumStr
                    If digitSum > 9 Then steps = ReductionSteps(digitSum)
                    rootValue = CLng(AmnroModel.DRootSigned(signedSumStr))
                    rootText = CStr(AmnroModel.DRootSignedText(signedSumStr))
                Else
                    If signedSumStr <> CStr(digitSum) Then
                        sumLine = "digits " & digitSumLine & " | signed " & signedSumStr
                    Else
                        sumLine = digitSumLine
                    End If
                    If digitSum > 9 Then steps = ReductionSteps(digitSum)
                    rootValue = CLng(AmnroModel.DRoot(digitSum))
                    rootText = CStr(rootValue)
                End If
            End If

            opposLine = OpposFacts(digits, rootValue)
            gaussLine = GaussSignedTokens(tokens, count)
            numberText = AmnroModel.JoinedNumberText(tokens, tokJoined, count)
            letterLine = LetterGridTokens(tokens, count, True)
            letterLineFull = LetterGridTokens(tokens, count, False)
        End If
    End If

    RememberPieces numberText, sumLine, steps, rootText, opposLine, gaussLine, letterLine, letterLineFull
    If mOverlayOn Then
        ShowRootOverlay rootText, sumLine, steps, opposLine, signLine, numberText, gaussLine, letterLine
    Else
        Application.DisplayStatusBar = True
        If Len(rootText) = 0 Then
            SetStatusText ""
        Else
            SetStatusText ShortStatus(numberText, sumLine, rootText)
        End If
    End If
    If mRootTint Or mLetterTint Then
        If count > 0 Then
            ApplyTint scan, rootValue
        End If
    End If
End Sub

Public Sub ShowRootOverlay(ByVal rootText As String, Optional ByVal sumLine As String = "", Optional ByVal steps As String = "", Optional ByVal opposLine As String = "", Optional ByVal signLine As String = "", Optional ByVal numberText As String = "", Optional ByVal gaussLine As String = "", Optional ByVal letterLine As String = "")
    Application.DisplayStatusBar = True
    RootPopup.Show vbModeless
    RootPopup.ApplyFacts sumLine, rootText, steps, opposLine, signLine, numberText, gaussLine, letterLine
    If Len(rootText) = 0 Then
        SetStatusText ""
        ReturnFocusToSheet
        Exit Sub
    End If
    SetStatusText ShortStatus(numberText, sumLine, rootText)
    ReturnFocusToSheet
End Sub
Public Sub ToggleOverlay()
    mOverlayOn = Not mOverlayOn
    If Not mOverlayOn Then
        HideRootOverlay
        SetStatusText "Facts off"
        Exit Sub
    End If
    If TypeName(ActiveSheet) = "Worksheet" Then
        If TypeName(Selection) = "Range" Then
            ShowSelectionRoot ActiveSheet, Selection
            Exit Sub
        End If
    End If
    ShowRootOverlay ""
End Sub

Public Sub EnsureIntelliSense()
    Dim xllPath As String
    Dim item As AddIn

    xllPath = ThisWorkbook.path & "\ExcelDna.IntelliSense64.xll"
    If Len(Dir$(xllPath)) = 0 Then
        Exit Sub
    End If
    On Error Resume Next
    For Each item In Application.AddIns
        If InStr(1, item.FullName, "ExcelDna.IntelliSense", vbTextCompare) > 0 Then
            item.Installed = False
        End If
    Next item
    Application.RegisterXLL xllPath
End Sub

Public Sub InstallOverlayKey()
    On Error Resume Next
    Application.OnKey "^+f", "'" & ThisWorkbook.Name & "'!DigitBoard.ToggleOverlay"
End Sub

Public Sub RemoveOverlayKey()
    On Error Resume Next
    Application.OnKey "^+f"
End Sub


Private Function ShortStatus(ByVal numberText As String, ByVal sumLine As String, ByVal rootText As String) As String
    Dim textValue As String
    Dim shown As String
    Dim mark As Long

    textValue = "root " & rootText
    If Left$(sumLine, 6) = "total " Then
        mark = InStr(sumLine, "=")
        If mark > 0 Then
            shown = Mid$(sumLine, mark + 1)
            mark = InStr(shown, "|")
            If mark > 0 Then shown = Left$(shown, mark - 1)
            shown = Trim$(shown)
            textValue = AppendBar("total " & shown, "root " & rootText)
            mark = InStr(sumLine, "| product ")
            If mark > 0 Then
                shown = Mid$(sumLine, mark + 2)
                mark = InStr(shown, "|")
                If mark > 0 Then shown = Left$(shown, mark - 1)
                mark = InStrRev(shown, "=")
                If mark > 0 Then textValue = AppendBar(textValue, "product " & Trim$(Mid$(shown, mark + 1)))
            End If
        End If
        If Len(numberText) > 0 Then
            shown = numberText
            If Len(shown) > 40 Then shown = Left$(shown, 40) & "..."
            textValue = AppendBar(textValue, "number " & shown)
        End If
        ShortStatus = textValue
        Exit Function
    End If
    mark = InStrRev(sumLine, "=")
    If mark > 0 Then
        textValue = AppendBar("sum " & Trim$(mid$(sumLine, mark + 1)), textValue)
    End If
    If Len(numberText) > 0 Then
        shown = numberText
        If Len(shown) > 18 Then
            shown = Left$(shown, 18) & "..."
        End If
        textValue = AppendBar("number " & shown, textValue)
    End If
    ShortStatus = textValue
End Function

Private Sub SetStatusText(ByVal textValue As String)
    On Error GoTo StatusFailed
    If Len(textValue) = 0 Then
        Application.StatusBar = False
        Exit Sub
    End If
    If Len(textValue) > 180 Then
        textValue = Left$(textValue, 177) & "..."
    End If
    Application.StatusBar = textValue
    Exit Sub
StatusFailed:
    Application.StatusBar = False
End Sub

Private Function AppendBar(ByVal current As String, ByVal extra As String) As String
    If Len(extra) = 0 Then
        AppendBar = current
        Exit Function
    End If
    If Len(current) = 0 Then
        AppendBar = extra
    Else
        AppendBar = current & " | " & extra
    End If
End Function

Public Sub ReturnFocusToSheet()
    SetForegroundWindow Application.hwnd
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.Activate
    End If
End Sub

Public Sub ClearSelected()
    Dim ws As Worksheet
    Dim target As Range
    Dim area As Range
    Dim cell As Range
    Dim eventsWere As Boolean

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set target = Selection
    If target Is Nothing Then Exit Sub
    If Not ActionSelectionAllowed(target, 2000) Then Exit Sub

    RestoreTint
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    If IsLargeScan(target) Then
        For Each area In target.Areas
            If Not IsNull(area.MergeCells) Then
                If Not CBool(area.MergeCells) Then
                    StyleEmptySquare area
                    GoTo NextArea
                End If
            End If
            For Each cell In area.Cells
                If Not SkipMergeDuplicate(cell) Then StyleEmptySquare cell
            Next cell
NextArea:
        Next area
    Else
        For Each cell In target.Cells
            If Not SkipMergeDuplicate(cell) Then
                StyleEmptySquare cell
            End If
        Next cell
    End If
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, target
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Public Sub ClearEmptied(ByVal ws As Worksheet, ByVal target As Range)
    Dim cell As Range
    Dim boardTarget As Range
    Dim eventsWere As Boolean

    If ws Is Nothing Then Exit Sub
    If target Is Nothing Then Exit Sub
    If target.Cells.CountLarge > 500 Then
        If Not IsBoardSheet(ws) Then Exit Sub
        Set boardTarget = Intersect(target, BoardRange(ws))
        If boardTarget Is Nothing Then Exit Sub
        eventsWere = Application.EnableEvents
        On Error GoTo Cleanup
        Application.EnableEvents = False
        StyleBlankCells boardTarget, True
        GoTo Cleanup
    End If
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For Each cell In target.Cells
        If Not cell.MergeCells Then
            If IsEmpty(cell.Value) Then
                If BoardContains(cell.Row, cell.Column, cell.Row, cell.Column) Then
                    StyleEmptySquare cell
                End If
            End If
        End If
    Next cell
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Public Sub ToggleSign()
    Dim ws As Worksheet
    Dim target As Range
    Dim actionScan As Range
    Dim cell As Range
    Dim raw As String
    Dim eventsWere As Boolean

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set target = Selection
    If target Is Nothing Then Exit Sub
    If Not ActionSelectionAllowed(target, 500) Then Exit Sub
    Set actionScan = PopulatedCells(target)
    If actionScan Is Nothing Then Exit Sub

    RestoreTint
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For Each cell In actionScan.Cells
        If Not SkipMergeDuplicate(cell) Then
            If Not FlipSignSymbol(cell) Then
                raw = Trim$(CellDigits(cell))
                If AmnroModel.IsSignedNumberString(raw) Then
                    FlipCellText cell, raw
                End If
            End If
        End If
    Next cell
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, target
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub
Public Sub ReverseDigits()
    Dim ws As Worksheet
    Dim target As Range
    Dim cell As Range
    Dim count As Long
    Dim index As Long
    Dim texts() As String
    Dim cells() As Range
    Dim raw As String
    Dim eventsWere As Boolean
    Dim actionList() As Range
    Dim actionCount As Long
    Dim actionIndex As Long
    Dim beforeGroups As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set target = Selection
    If target Is Nothing Then Exit Sub
    If Not ActionSelectionAllowed(target, 500) Then Exit Sub

    RestoreTint
    beforeGroups = JoinVisualState(target)
    ActionCells target, actionList, actionCount
    count = 0
    ReDim texts(1 To 1)
    ReDim cells(1 To 1)
    For actionIndex = 1 To actionCount
        Set cell = actionList(actionIndex)
        If Not SkipMergeDuplicate(cell) Then
            raw = Trim$(CellDigits(cell))
            If AmnroModel.IsSignedNumberString(raw) Then
                count = count + 1
                ReDim Preserve texts(1 To count)
                ReDim Preserve cells(1 To count)
                texts(count) = raw
                Set cells(count) = cell
            End If
        End If
    Next actionIndex
    If count = 0 Then Exit Sub

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    If count = 1 Then
        WriteSignedText cells(1), AmnroModel.ReverseDigitString(texts(1))
    Else
        For index = 1 To count
            WriteSignedText cells(index), texts(count - index + 1)
        Next index
    End If
    RestoreJoinVisualState ws, beforeGroups
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, target
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Function ReverseValue(ByVal value As Long) As Long
    Dim textValue As String
    Dim index As Long
    Dim flipped As String

    textValue = CStr(Abs(value))
    For index = Len(textValue) To 1 Step -1
        flipped = flipped & mid$(textValue, index, 1)
    Next index
    ReverseValue = CLng(flipped)
    If value < 0 Then
        ReverseValue = -ReverseValue
    End If
End Function

Private Sub WriteSigned(ByVal cell As Range, ByVal value As Long, ByVal plusPrefix As Boolean)
    Dim nextText As String

    nextText = CStr(Abs(value))
    If value < 0 Then
        nextText = "-" & nextText
    ElseIf plusPrefix Then
        nextText = "+" & nextText
    End If
    cell.numberFormat = "@"
    cell.value = nextText
    cell.Font.Name = "Calibri"
    cell.Font.Size = DIGIT_FONT
    cell.Font.Bold = False
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment = xlCenter
    cell.ShrinkToFit = False
    If mDigitColors And Abs(value) <= 9 Then
        ApplyDigitColor cell, Abs(value)
    End If
End Sub

Public Sub ToggleOppos()
    Dim ws As Worksheet
    Dim target As Range
    Dim cell As Range
    Dim raw As String
    Dim eventsWere As Boolean
    Dim actionList() As Range
    Dim actionCount As Long
    Dim actionIndex As Long
    Dim beforeGroups As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set target = Selection
    If target Is Nothing Then Exit Sub
    If Not ActionSelectionAllowed(target, 500) Then Exit Sub

    RestoreTint
    beforeGroups = JoinVisualState(target)
    ActionCells target, actionList, actionCount
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For actionIndex = 1 To actionCount
        Set cell = actionList(actionIndex)
        If Not SkipMergeDuplicate(cell) Then
            raw = Trim$(CellDigits(cell))
            If AmnroModel.IsSignedNumberString(raw) Then
                WriteSignedText cell, AmnroModel.OppositeDigitString(raw)
            End If
        End If
    Next actionIndex
    RestoreJoinVisualState ws, beforeGroups
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, target
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Sub WriteOppos(ByVal cell As Range, ByVal value As Long)
    Dim raw As String
    Dim nextText As String
    Dim digitText As String

    raw = Trim$(CellDigits(cell))
    digitText = OpposDigits(Abs(value))
    If Left$(raw, 1) = "+" Then
        nextText = "+" & digitText
    ElseIf value < 0 Then
        nextText = "-" & digitText
    Else
        nextText = digitText
    End If
    cell.numberFormat = "@"
    cell.value = nextText
    cell.Font.Name = "Calibri"
    cell.Font.Size = DIGIT_FONT
    cell.Font.Bold = False
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment = xlCenter
    cell.ShrinkToFit = False
    If mDigitColors And Len(digitText) = 1 Then
        ApplyDigitColor cell, CLng(digitText)
    End If
End Sub
Private Function FlipSignSymbol(ByVal cell As Range) As Boolean
    Dim raw As String

    raw = Trim$(CellDigits(cell))
    If raw <> "+" And raw <> "-" Then
        Exit Function
    End If
    If raw = "+" Then
        raw = "-"
    Else
        raw = "+"
    End If
    cell.numberFormat = "@"
    cell.value = raw
    cell.Font.Name = "Calibri"
    cell.Font.Size = DIGIT_FONT
    cell.Font.Bold = False
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment = xlCenter
    cell.ShrinkToFit = False
    FlipSignSymbol = True
End Function

Private Function OpposDigits(ByVal value As Long) As String
    Dim textValue As String
    Dim index As Long
    Dim digit As Long
    Dim result As String

    textValue = CStr(Abs(value))
    For index = 1 To Len(textValue)
        digit = Asc(mid$(textValue, index, 1)) - Asc("0")
        result = result & CStr(9 - digit)
    Next index
    OpposDigits = result
End Function


Private Sub WriteSignedText(ByVal cell As Range, ByVal nextText As String)
    cell.NumberFormat = "@"
    cell.Value = nextText
    cell.Font.Name = "Calibri"
    cell.Font.Size = DIGIT_FONT
    cell.Font.Bold = False
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment = xlCenter
    cell.ShrinkToFit = False
End Sub

Private Sub FlipCellText(ByVal cell As Range, ByVal raw As String)
    Dim nextText As String

    If Left$(raw, 1) = "-" Then
        nextText = "+" & Mid$(raw, 2)
    ElseIf Left$(raw, 1) = "+" Then
        nextText = "-" & Mid$(raw, 2)
    Else
        nextText = "-" & raw
    End If
    WriteSignedText cell, nextText
End Sub

Private Sub CollectTokens(ByVal scan As Range, ByRef tokens() As String, ByRef count As Long)
    Dim joinedFlags() As Boolean

    CollectTokensJoined scan, tokens, joinedFlags, count
End Sub

' Tokenizer shared by Facts and Steps, with join-group flags for Facts.
Private Sub CollectTokensJoined(ByVal scan As Range, ByRef tokens() As String, ByRef tokJoined() As Boolean, ByRef count As Long)
    Dim cells() As Range
    Dim cellCount As Long
    Dim cellTexts() As String
    Dim cellRows() As Long
    Dim cellCols() As Long
    Dim cellJoin() As Long
    Dim expandedRows() As Long
    Dim expandedCols() As Long
    Dim expandedCount As Long
    Dim usable As Long
    Dim i As Long
    Dim hasJoins As Boolean
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim localCount As Long
    Dim localRows() As Long
    Dim localStart() As Long
    Dim localEnd() As Long
    Dim localSigns() As Boolean

    count = 0
    ReDim tokens(1 To 1)
    ReDim tokJoined(1 To 1)
    If scan Is Nothing Then Exit Sub
    OrderedCells scan, cells, cellCount
    If cellCount < 1 Then Exit Sub

    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    ReDim cellTexts(1 To cellCount)
    ReDim cellRows(1 To cellCount)
    ReDim cellCols(1 To cellCount)
    usable = 0
    For i = 1 To cellCount
        If Not SkipMergeDuplicate(cells(i)) Then
            usable = usable + 1
            cellTexts(usable) = CellDigits(cells(i))
            cellRows(usable) = cells(i).Row
            cellCols(usable) = cells(i).Column
        End If
    Next i
    If usable < 1 Then Exit Sub
    LocalJoinGroups scan, gSheets, gRows, gStart, gEnd, gCount, True, localRows, localStart, localEnd, localSigns, localCount
    If localCount > 0 Then
        AmnroModel.ExpandJoinedCoordinates cellRows, cellCols, usable, localRows, localStart, localEnd, localSigns, localCount, expandedRows, expandedCols, expandedCount
        If CoordinatesDiffer(cellRows, cellCols, usable, expandedRows, expandedCols, expandedCount) Then
            usable = expandedCount
            ReDim cellTexts(1 To usable)
            ReDim cellRows(1 To usable)
            ReDim cellCols(1 To usable)
            For i = 1 To usable
                cellRows(i) = expandedRows(i)
                cellCols(i) = expandedCols(i)
                cellTexts(i) = CellDigits(scan.Worksheet.Cells(cellRows(i), cellCols(i)))
            Next i
        End If
    End If

    ReDim cellJoin(1 To usable)
    If gCount > 0 Then
        For i = 1 To usable
            cellJoin(i) = JoinGroupIdAt(gSheets, gRows, gStart, gEnd, gCount, scan.Worksheet.Name, cellRows(i), cellCols(i))
            If cellJoin(i) <> 0 Then hasJoins = True
        Next i
    End If
    AmnroModel.TokenizeCellsMarked cellTexts, cellRows, cellCols, cellJoin, hasJoins, usable, tokens, tokJoined, count
End Sub

Private Sub LocalJoinGroups(ByVal scan As Range, ByRef gSheets() As String, ByRef gRows() As Long, ByRef gStart() As Long, ByRef gEnd() As Long, ByVal gCount As Long, ByVal includeSign As Boolean, ByRef localRows() As Long, ByRef localStart() As Long, ByRef localEnd() As Long, ByRef localSigns() As Boolean, ByRef localCount As Long)
    Dim g As Long
    Dim signText As String
    Dim ws As Worksheet

    localCount = 0
    ReDim localRows(1 To gCount + 1)
    ReDim localStart(1 To gCount + 1)
    ReDim localEnd(1 To gCount + 1)
    ReDim localSigns(1 To gCount + 1)
    Set ws = scan.Worksheet
    If Not ws.Parent Is ThisWorkbook Then Exit Sub
    If Not IsBoardSheet(ws) Then Exit Sub
    For g = 1 To gCount
        If StrComp(gSheets(g), ws.Name, vbTextCompare) = 0 Then
            If Not JoinGroupTouches(scan, gRows(g), gStart(g), gEnd(g)) Then GoTo NextLocalGroup
            If JoinGroupIsValid(ws, gRows(g), gStart(g), gEnd(g)) Then
                localCount = localCount + 1
                localRows(localCount) = gRows(g)
                localStart(localCount) = gStart(g)
                localEnd(localCount) = gEnd(g)
                If includeSign Then
                    signText = Trim$(CellDigits(ws.Cells(gRows(g), gStart(g) - 1)))
                    localSigns(localCount) = (signText = "+" Or signText = "-")
                End If
            End If
        End If
NextLocalGroup:
    Next g
End Sub

Private Function JoinGroupTouches(ByVal scan As Range, ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long) As Boolean
    Dim ws As Worksheet

    Set ws = scan.Worksheet
    If Not BoardContains(r, c1, r, c2) Then Exit Function
    JoinGroupTouches = Not Intersect(scan, ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))) Is Nothing
End Function

Private Function JoinGroupIsValid(ByVal ws As Worksheet, ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long) As Boolean
    Dim c As Long

    If c2 <= c1 Then Exit Function
    If Not BoardContains(r, c1, r, c2) Then Exit Function
    For c = c1 To c2
        If Not IsSingleDigitCell(ws.Cells(r, c)) Then Exit Function
    Next c
    JoinGroupIsValid = True
End Function

Private Function CoordinatesDiffer(ByRef aRows() As Long, ByRef aCols() As Long, ByVal aCount As Long, ByRef bRows() As Long, ByRef bCols() As Long, ByVal bCount As Long) As Boolean
    Dim i As Long

    If aCount <> bCount Then
        CoordinatesDiffer = True
        Exit Function
    End If
    For i = 1 To aCount
        If aRows(i) <> bRows(i) Or aCols(i) <> bCols(i) Then
            CoordinatesDiffer = True
            Exit Function
        End If
    Next i
End Function

' Return a range covering the selection plus every joined group it touches.
' The visible worksheet selection itself is not changed.
Private Function ExpandJoinedRange(ByVal scan As Range, ByVal includeSign As Boolean) As Range
    Dim result As Range
    Dim ws As Worksheet
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim localRows() As Long
    Dim localStart() As Long
    Dim localEnd() As Long
    Dim localSigns() As Boolean
    Dim localCount As Long
    Dim g As Long
    Dim c1 As Long
    Dim block As Range

    Set result = scan
    If scan Is Nothing Then Exit Function
    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    If gCount > 0 Then
        LocalJoinGroups scan, gSheets, gRows, gStart, gEnd, gCount, includeSign, localRows, localStart, localEnd, localSigns, localCount
        Set ws = scan.Worksheet
        For g = 1 To localCount
            Set block = ws.Range(ws.Cells(localRows(g), localStart(g)), ws.Cells(localRows(g), localEnd(g)))
            If Not Intersect(scan, block) Is Nothing Then
                c1 = localStart(g)
                If localSigns(g) Then c1 = c1 - 1
                Set block = ws.Range(ws.Cells(localRows(g), c1), ws.Cells(localRows(g), localEnd(g)))
                Set result = Union(result, block)
            End If
        Next g
    End If
    Set ExpandJoinedRange = result
End Function

Private Function SignedSumTokens(ByRef tokens() As String, ByVal count As Long, ByRef hasDecimal As Boolean, ByRef dblTotal As Double) As String
    Dim i As Long
    Dim sumStr As String

    hasDecimal = False
    dblTotal = 0#
    sumStr = "0"
    For i = 1 To count
        If InStr(tokens(i), ".") > 0 Then
            hasDecimal = True
        End If
        On Error Resume Next
        dblTotal = dblTotal + CDbl(tokens(i))
        On Error GoTo 0
        If Not hasDecimal Then
            sumStr = AmnroModel.AddBigIntStrings(sumStr, tokens(i))
        End If
    Next i
    SignedSumTokens = sumStr
End Function

Private Function AbsDigitsTokens(ByRef tokens() As String, ByVal count As Long) As String
    Dim i As Long
    Dim outStr As String

    For i = 1 To count
        outStr = outStr & AmnroModel.ExtractUnsignedDigits(tokens(i))
    Next i
    AbsDigitsTokens = outStr
End Function

Private Function NumberCopyTokens(ByRef tokens() As String, ByVal count As Long) As String
    Dim i As Long
    Dim outStr As String

    For i = 1 To count
        If i > 1 Then outStr = outStr & " "
        outStr = outStr & tokens(i)
    Next i
    NumberCopyTokens = outStr
End Function

Private Function GaussSignedTokens(ByRef tokens() As String, ByVal count As Long) As String
    Dim leftIdx As Long
    Dim rightIdx As Long
    Dim pairs As String
    Dim aVal As Double
    Dim bVal As Double
    Dim pairSum As Double
    Dim shown As Long
    Dim allEqual As Boolean
    Dim firstSum As Double
    Dim hasFirst As Boolean
    Dim totalPairs As Long

    If count < 2 Then Exit Function
    leftIdx = 1
    rightIdx = count
    allEqual = True
    Do While leftIdx < rightIdx
        On Error Resume Next
        aVal = CDbl(tokens(leftIdx))
        bVal = CDbl(tokens(rightIdx))
        On Error GoTo 0
        pairSum = aVal + bVal
        totalPairs = totalPairs + 1
        If Not hasFirst Then
            firstSum = pairSum
            hasFirst = True
        ElseIf pairSum <> firstSum Then
            allEqual = False
        End If
        If shown < 6 Then
            If Len(pairs) > 0 Then pairs = pairs & ", "
            pairs = pairs & tokens(leftIdx) & "+" & tokens(rightIdx) & "=" & CStr(pairSum)
            shown = shown + 1
        End If
        leftIdx = leftIdx + 1
        rightIdx = rightIdx - 1
    Loop
    If totalPairs > 6 Then pairs = pairs & ", ..."
    If leftIdx = rightIdx Then
        pairs = pairs & " | mid " & tokens(leftIdx)
    End If
    If allEqual And hasFirst Then
        pairs = pairs & " (all " & CStr(firstSum) & ")"
    End If
    GaussSignedTokens = "gauss " & pairs
End Function

Private Function TrySigned(ByVal cell As Range, ByRef value As Long) As Boolean
    Dim textValue As String

    textValue = Trim$(CellDigits(cell))
    If Len(textValue) = 0 Then
        Exit Function
    End If
    If Left$(textValue, 1) = "+" Then
        textValue = mid$(textValue, 2)
    End If
    If Len(textValue) = 0 Then
        Exit Function
    End If
    If Not IsNumeric(textValue) Then
        Exit Function
    End If
    If InStr(textValue, ".") > 0 Then
        Exit Function
    End If
    value = CLng(textValue)
    TrySigned = True
End Function

Private Sub CollectSigned(ByVal scan As Range, ByRef values() As Long, ByRef count As Long)
    Dim cells() As Range
    Dim cellCount As Long
    Dim index As Long
    Dim value As Long

    count = 0
    ReDim values(1 To 1)
    OrderedCells scan, cells, cellCount
    For index = 1 To cellCount
        If Not SkipMergeDuplicate(cells(index)) Then
            If TrySigned(cells(index), value) Then
                count = count + 1
                ReDim Preserve values(1 To count)
                values(count) = value
            End If
        End If
    Next index
End Sub

Private Function SignedSumLine(ByRef values() As Long, ByVal count As Long, ByRef total As Long) As String
    Dim index As Long
    Dim parts As String

    total = 0
    For index = 1 To count
        total = total + values(index)
        If index = 1 Then
            parts = CStr(values(index))
        Else
            parts = parts & " + " & CStr(values(index))
        End If
    Next index
    SignedSumLine = parts & " = " & CStr(total)
End Function

Private Function AbsDigits(ByRef values() As Long, ByVal count As Long) As String
    Dim index As Long
    Dim textValue As String

    For index = 1 To count
        textValue = textValue & CStr(Abs(values(index)))
    Next index
    AbsDigits = textValue
End Function

Private Function NumberCopy(ByRef values() As Long, ByVal count As Long) As String
    Dim index As Long
    Dim anyNeg As Boolean
    Dim textValue As String

    For index = 1 To count
        If values(index) < 0 Then
            anyNeg = True
        End If
    Next index
    If Not anyNeg Then
        NumberCopy = AbsDigits(values, count)
        Exit Function
    End If
    For index = 1 To count
        If index = 1 Then
            textValue = CStr(values(index))
        ElseIf values(index) < 0 Then
            textValue = textValue & CStr(values(index))
        Else
            textValue = textValue & "+" & CStr(values(index))
        End If
    Next index
    NumberCopy = textValue
End Function

Private Function GaussSigned(ByRef values() As Long, ByVal count As Long) As String
    Dim pairCount As Long
    Dim index As Long
    Dim pairSum As Long
    Dim pairs As String
    Dim results As String
    Dim total As Long
    Dim terms As Long
    Dim mid As Long

    If count < 2 Then
        Exit Function
    End If
    pairCount = count \ 2
    For index = 1 To pairCount
        pairSum = values(index) + values(count - index + 1)
        total = total + pairSum
        terms = terms + 1
        If Len(pairs) > 0 Then
            pairs = pairs & ", "
        End If
        pairs = pairs & CStr(values(index)) & "+" & WrapNeg(values(count - index + 1)) & "=" & CStr(pairSum)
        If Len(results) > 0 Then
            results = results & "+"
        End If
        results = results & CStr(pairSum)
    Next index
    If count Mod 2 = 1 Then
        mid = values(pairCount + 1)
        total = total + mid
        terms = terms + 1
        If Len(pairs) > 0 Then
            pairs = pairs & ", "
        End If
        pairs = pairs & CStr(mid)
        If Len(results) > 0 Then
            results = results & "+"
        End If
        results = results & CStr(mid)
    End If
    GaussSigned = pairs
    If terms > 1 Then
        GaussSigned = GaussSigned & " | " & results & "=" & CStr(total)
    End If
End Function

Private Function WrapNeg(ByVal value As Long) As String
    If value < 0 Then
        WrapNeg = "(" & CStr(value) & ")"
    Else
        WrapNeg = CStr(value)
    End If
End Function


Public Sub RepeatAdd()
    ShowStepForm "add"
End Sub

Public Sub StepMultiply()
    ShowStepForm "times"
End Sub

Public Sub ShowStepForm(ByVal kind As String)
    RememberStart
    StepsForm.Prepare kind
    StepsForm.Show vbModeless
End Sub

Private Sub RememberStart()
    If TypeName(Selection) <> "Range" Then
        Exit Sub
    End If
    mStartSheet = Selection.Worksheet.Name
    mStartAddr = Selection.cells(1).Address(False, False)
End Sub

Private Function StartAt(ByRef ws As Worksheet, ByRef startRow As Long, ByRef startCol As Long) As Boolean
    Dim cell As Range

    On Error Resume Next
    If Len(mStartSheet) > 0 And Len(mStartAddr) > 0 Then
        Set ws = ThisWorkbook.Worksheets(mStartSheet)
        If Not ws Is Nothing Then
            Set cell = ws.Range(mStartAddr)
        End If
    End If
    On Error GoTo 0
    If cell Is Nothing Then
        If TypeName(ActiveSheet) <> "Worksheet" Then
            Exit Function
        End If
        Set ws = ActiveSheet
        Set cell = ActiveCell
    End If
    If cell Is Nothing Then
        Exit Function
    End If
    startRow = cell.Row
    startCol = cell.Column
    StartAt = True
End Function

Public Sub DescribeSteps()
    On Error Resume Next
    Application.MacroOptions Macro:="AddSteps", description:="Spills that many totals, counting the start as the first.", Category:="Arithmetic", StatusBar:="AddSteps(Start, Add, Times, [Gap], [Pad], [Down], [Split])", ArgumentDescriptions:=Array("Starting number. Counted as the first total.", "Amount added each time.", "How many totals, including the start.", "Optional. TRUE leaves a blank cell between totals.", "Optional. TRUE returns padded text such as 01. Omit it for numbers.", "Optional. TRUE spills down. Omit it for a row.", "Optional. TRUE puts each digit, and a decimal point, in its own cell.")
    Application.MacroOptions Macro:="TimesSteps", description:="Spills the number times 1 through the count.", Category:="Arithmetic", StatusBar:="TimesSteps(Number, Times, [Gap], [Pad], [Down], [Split])", ArgumentDescriptions:=Array("Number to multiply.", "How many products, from 1 through this count.", "Optional. TRUE leaves a blank cell between products.", "Optional. TRUE returns padded text such as 08. Omit it for numbers.", "Optional. TRUE spills down. Omit it for a row.", "Optional. TRUE puts each digit, and a decimal point, in its own cell.")
End Sub

Public Sub StepDefaults(ByVal kind As String, ByRef numberText As String, ByRef stepText As String, ByRef timesText As String)
    Dim values() As Double
    Dim count As Long
    Dim anchorRow As Long

    numberText = ""
    stepText = ""
    timesText = ""
    If TypeName(Selection) <> "Range" Then
        Exit Sub
    End If
    If Not ActionSelectionAllowed(Selection, 500) Then
        Exit Sub
    End If
    CollectRuns Selection, values, count, anchorRow
    If count < 1 Then
        Exit Sub
    End If
    numberText = WholeText(values(1))
    If kind = "add" Then
        If count >= 2 Then
            stepText = WholeText(values(2))
        End If
        If count >= 3 Then
            timesText = WholeText(values(3))
        End If
    ElseIf count >= 2 Then
        timesText = WholeText(values(2))
    End If
End Sub

Public Function StepFormula(ByVal kind As String, ByVal numberText As String, ByVal stepText As String, ByVal timesText As String, Optional ByVal wantGap As Boolean = False, Optional ByVal wantPad As Boolean = True, Optional ByVal wantDown As Boolean = False, Optional ByVal wantSplit As Boolean = False) As String
    Dim numberBit As String
    Dim stepBit As String
    Dim timesBit As String
    Dim gapBit As String
    Dim padBit As String
    Dim downBit As String
    Dim splitBit As String

    numberBit = Trim$(numberText)
    stepBit = Trim$(stepText)
    timesBit = Trim$(timesText)
    gapBit = IIf(wantGap, "TRUE", "FALSE")
    padBit = IIf(wantPad, "TRUE", "FALSE")
    downBit = IIf(wantDown, "TRUE", "FALSE")
    splitBit = IIf(wantSplit, "TRUE", "FALSE")

    If kind = "add" Then
        If Len(numberBit) = 0 Then numberBit = "3"
        If Len(stepBit) = 0 Then stepBit = "9"
        If Len(timesBit) = 0 Then timesBit = "11"
        StepFormula = "=AddSteps(" & numberBit & "," & stepBit & "," & timesBit & "," & gapBit & "," & padBit & "," & downBit & "," & splitBit & ")"
    Else
        If Len(numberBit) = 0 Then numberBit = "8"
        If Len(timesBit) = 0 Then timesBit = "9"
        StepFormula = "=TimesSteps(" & numberBit & "," & timesBit & "," & gapBit & "," & padBit & "," & downBit & "," & splitBit & ")"
    End If
End Function

Public Function StepPreview(ByVal kind As String, ByVal numberText As String, ByVal stepText As String, ByVal timesText As String, Optional ByVal wantPad As Boolean = True) As String
    Dim texts() As String
    Dim textCount As Long
    Dim message As String

    message = FillStep(kind, numberText, stepText, timesText, texts, textCount)
    If Len(message) > 0 Then
        StepPreview = message
        Exit Function
    End If
    PadTexts texts, textCount, wantPad
    StepPreview = JoinStep(texts, textCount)
End Function

Public Function ApplyStepInput(ByVal kind As String, ByVal numberText As String, ByVal stepText As String, ByVal timesText As String, Optional ByVal wantGap As Boolean = False, Optional ByVal wantPad As Boolean = True, Optional ByVal wantDown As Boolean = False, Optional ByVal wantStack As Boolean = False) As String
    Dim texts() As String
    Dim textCount As Long
    Dim message As String
    Dim ws As Worksheet
    Dim startRow As Long
    Dim startCol As Long

    message = PrepareStepWrite(kind, numberText, stepText, timesText, wantPad, _
                               ws, startRow, startCol, texts, textCount)
    If Len(message) > 0 Then
        ApplyStepInput = message
        Exit Function
    End If
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    WriteRuns ws, startRow, startCol, texts, textCount, wantGap, wantDown, wantStack
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    SetStatusText StepFormula(kind, numberText, stepText, timesText, wantGap, wantPad, wantDown)
    ReturnFocusToSheet
    ApplyStepInput = ""
End Function

' Shared by the Steps form and tests. Resolves the current selection without writing cells.
Public Function PrepareStepWrite(ByVal kind As String, ByVal numberText As String, ByVal stepText As String, _
                               ByVal timesText As String, ByVal wantPad As Boolean, ByRef ws As Worksheet, _
                               ByRef startRow As Long, ByRef startCol As Long, ByRef texts() As String, _
                               ByRef textCount As Long) As String
    Dim message As String

    message = FillStep(kind, numberText, stepText, timesText, texts, textCount)
    If Len(message) > 0 Then
        PrepareStepWrite = message
        Exit Function
    End If
    If TypeName(Selection) = "Range" Then
        RememberStart
    End If
    If Not StartAt(ws, startRow, startCol) Then
        PrepareStepWrite = "Select a starting cell"
        Exit Function
    End If
    PadTexts texts, textCount, wantPad
    PrepareStepWrite = ""
End Function

Public Function AddSteps(ByVal Start As Double, ByVal Add As Double, ByVal times As Double, Optional ByVal Gap As Boolean = False, Optional ByVal Pad As Boolean = False, Optional ByVal down As Boolean = False, Optional ByVal Split As Boolean = False) As Variant
    AddSteps = StepArray("add", Start, Add, times, Gap, Pad, down, Split)
End Function

Public Function TimesSteps(ByVal number As Double, ByVal times As Double, Optional ByVal Gap As Boolean = False, Optional ByVal Pad As Boolean = False, Optional ByVal down As Boolean = False, Optional ByVal Split As Boolean = False) As Variant
    TimesSteps = StepArray("times", number, 0, times, Gap, Pad, down, Split)
End Function
Private Function StepArray(ByVal kind As String, ByVal firstValue As Double, ByVal secondValue As Double, ByVal timesValue As Double, ByVal wantGap As Boolean, ByVal wantPad As Boolean, ByVal wantDown As Boolean, ByVal wantSplit As Boolean) As Variant
    Dim texts() As String
    Dim pieces() As String
    Dim textCount As Long
    Dim pieceCount As Long
    Dim message As String
    Dim result() As Variant
    Dim index As Long
    Dim slot As Long

    If Not AmnroModel.IsWholeNumber(firstValue) Or Not AmnroModel.IsWholeNumber(secondValue) Or Not AmnroModel.IsWholeNumber(timesValue) Then
        StepArray = CVErr(xlErrValue)
        Exit Function
    End If
    message = FillStep(kind, WholeText(firstValue), WholeText(secondValue), WholeText(timesValue), texts, textCount)
    If Len(message) > 0 Then
        StepArray = CVErr(xlErrValue)
        Exit Function
    End If
    If wantPad Then
        PadTexts texts, textCount, True
    End If
    If wantSplit Then
        pieceCount = SplitPieces(texts, textCount, wantGap, pieces)
    Else
        pieceCount = textCount
        ReDim pieces(1 To textCount)
        For index = 1 To textCount
            pieces(index) = texts(index)
        Next index
        If wantGap And textCount > 1 Then
            pieceCount = textCount * 2 - 1
            ReDim pieces(1 To pieceCount)
            slot = 1
            For index = 1 To textCount
                pieces(slot) = texts(index)
                slot = slot + 1
                If index < textCount Then
                    pieces(slot) = ""
                    slot = slot + 1
                End If
            Next index
        End If
    End If
    If wantDown Then
        ReDim result(1 To pieceCount, 1 To 1)
    Else
        ReDim result(1 To 1, 1 To pieceCount)
    End If
    For index = 1 To pieceCount
        If wantDown Then
            result(index, 1) = PieceValue(pieces(index), wantPad, wantSplit)
        Else
            result(1, index) = PieceValue(pieces(index), wantPad, wantSplit)
        End If
    Next index
    StepArray = result
End Function

Private Function SplitPieces(ByRef texts() As String, ByVal textCount As Long, ByVal wantGap As Boolean, ByRef pieces() As String) As Long
    Dim index As Long
    Dim pos As Long
    Dim count As Long

    ReDim pieces(1 To 1)
    For index = 1 To textCount
        If index > 1 And wantGap Then
            count = count + 1
            ReDim Preserve pieces(1 To count)
            pieces(count) = ""
        End If
        For pos = 1 To Len(texts(index))
            count = count + 1
            ReDim Preserve pieces(1 To count)
            pieces(count) = mid$(texts(index), pos, 1)
        Next pos
    Next index
    SplitPieces = count
End Function

Private Function PieceValue(ByVal textValue As String, ByVal wantPad As Boolean, ByVal wantSplit As Boolean) As Variant
    If Len(textValue) = 0 Then
        PieceValue = ""
        Exit Function
    End If
    If textValue = "." Or textValue = "-" Or textValue = "+" Then
        PieceValue = textValue
        Exit Function
    End If
    If wantSplit Then
        PieceValue = CDbl(textValue)
        Exit Function
    End If
    PieceValue = StepCell(textValue, wantPad)
End Function
Private Function StepCell(ByVal textValue As String, ByVal wantPad As Boolean) As Variant
    If wantPad Then
        StepCell = PadDigits(textValue)
    Else
        StepCell = CDbl(textValue)
    End If
End Function

Private Sub PadTexts(ByRef texts() As String, ByVal textCount As Long, ByVal wantPad As Boolean)
    Dim index As Long

    If Not wantPad Then
        Exit Sub
    End If
    For index = 1 To textCount
        texts(index) = PadDigits(texts(index))
    Next index
End Sub

Private Function PadDigits(ByVal textValue As String) As String
    Dim signBit As String
    Dim body As String

    signBit = ""
    body = textValue
    If Left$(body, 1) = "-" Or Left$(body, 1) = "+" Then
        signBit = Left$(body, 1)
        body = mid$(body, 2)
    End If
    If Len(body) = 1 Then
        body = "0" & body
    End If
    PadDigits = signBit & body
End Function


Private Function StepSlots(ByVal textCount As Long, ByVal wantGap As Boolean) As Long
    StepSlots = textCount
    If wantGap And textCount > 1 Then
        StepSlots = textCount * 2 - 1
    End If
End Function

Private Function FillStep(ByVal kind As String, ByVal numberText As String, ByVal stepText As String, ByVal timesText As String, ByRef texts() As String, ByRef textCount As Long) As String
    Dim numberValue As Double
    Dim stepValue As Double
    Dim timesValue As Double
    Dim times As Long
    Dim finalValue As Double

    textCount = 0
    If Not ReadWhole(numberText, numberValue) Then
        FillStep = "Enter a whole number"
        Exit Function
    End If
    If kind = "add" Then
        If Not ReadWhole(stepText, stepValue) Then
            FillStep = "Enter the amount to add"
            Exit Function
        End If
    End If
    If Not ReadWhole(timesText, timesValue) Then
        FillStep = "Enter how many times"
        Exit Function
    End If
    If Not WholeCount(timesValue, times) Then
        FillStep = "Times must be 1 to 99"
        Exit Function
    End If
    If kind = "add" Then
        If Not BuildAdd(numberValue, stepValue, times, texts, textCount, finalValue) Then
            FillStep = "That sum is too large"
            Exit Function
        End If
    ElseIf Not BuildTimes(numberValue, times, texts, textCount, finalValue) Then
        FillStep = "That product is too large"
        Exit Function
    End If
    FillStep = ""
End Function

Private Function ReadWhole(ByVal textValue As String, ByRef value As Double) As Boolean
    If Not ParseRun(Trim$(textValue), value) Then
        Exit Function
    End If
    ReadWhole = True
End Function

Private Function JoinStep(ByRef texts() As String, ByVal textCount As Long) As String
    Dim index As Long
    Dim line As String

    For index = 1 To textCount
        If index = 1 Then
            line = texts(index)
        Else
            line = line & " " & texts(index)
        End If
    Next index
    JoinStep = line
End Function


Private Sub CollectRuns(ByVal scan As Range, ByRef values() As Double, ByRef count As Long, ByRef anchorRow As Long)
    Dim tokens() As String
    Dim tokCount As Long
    Dim i As Long
    Dim v As Double

    count = 0
    anchorRow = 0
    ReDim values(1 To 1)
    If scan Is Nothing Then Exit Sub
    anchorRow = scan.Row + scan.Rows.Count - 1
    CollectTokens scan, tokens, tokCount
    For i = 1 To tokCount
        If ParseRun(tokens(i), v) Then
            AddRunValue values, count, v
        End If
    Next i
End Sub

Private Sub FlushRun(ByRef run As String, ByRef runRow As Long, ByRef values() As Double, ByRef count As Long)
    Dim value As Double

    If Len(run) > 0 Then
        If ParseRun(run, value) Then
            AddRunValue values, count, value
        End If
    End If
    run = ""
    runRow = 0
End Sub

Private Sub AddRunValue(ByRef values() As Double, ByRef count As Long, ByVal value As Double)
    count = count + 1
    ReDim Preserve values(1 To count)
    values(count) = value
End Sub

Private Function IsDigitChar(ByVal textValue As String) As Boolean
    IsDigitChar = (Len(textValue) = 1 And textValue >= "0" And textValue <= "9")
End Function

Private Function IsSignChar(ByVal textValue As String) As Boolean
    IsSignChar = (textValue = "+" Or textValue = "-")
End Function

Private Function ParseRun(ByVal textValue As String, ByRef value As Double) As Boolean
    Dim body As String
    Dim sign As Double

    body = textValue
    sign = 1
    If Left$(body, 1) = "+" Or Left$(body, 1) = "-" Then
        If Left$(body, 1) = "-" Then
            sign = -1
        End If
        body = mid$(body, 2)
    End If
    If Len(body) = 0 Then
        Exit Function
    End If
    If Not IsNumeric(body) Then
        Exit Function
    End If
    If InStr(body, ".") > 0 Then
        Exit Function
    End If
    value = sign * CDbl(body)
    ParseRun = True
End Function

Private Function WholeCount(ByVal value As Double, ByRef times As Long) As Boolean
    If value <> Fix(value) Then Exit Function
    If value < 1 Or value > 1000 Then Exit Function
    times = CLng(value)
    WholeCount = True
End Function

Private Function FitsLong(ByVal value As Double) As Boolean
    FitsLong = (value >= -999999999999999# And value <= 999999999999999#)
End Function

Private Function WholeText(ByVal value As Double) As String
    If value < 0 Then
        WholeText = "-" & Format$(-value, "0")
    Else
        WholeText = Format$(value, "0")
    End If
End Function

Private Function BuildAdd(ByVal startValue As Double, ByVal stepValue As Double, ByVal times As Long, ByRef texts() As String, ByRef textCount As Long, ByRef finalValue As Double) As Boolean
    Dim index As Long
    Dim current As Double

    ReDim texts(1 To times)
    current = startValue
    For index = 1 To times
        If Not FitsLong(current) Then
            Exit Function
        End If
        texts(index) = WholeText(current)
        current = current + stepValue
    Next index
    textCount = times
    finalValue = startValue + stepValue * CDbl(times - 1)
    BuildAdd = True
End Function

Private Function BuildTimes(ByVal factor As Double, ByVal times As Long, ByRef texts() As String, ByRef textCount As Long, ByRef finalValue As Double) As Boolean
    Dim index As Long
    Dim current As Double

    ReDim texts(1 To times)
    For index = 1 To times
        current = factor * CDbl(index)
        If Not FitsLong(current) Then
            Exit Function
        End If
        texts(index) = WholeText(current)
    Next index
    textCount = times
    finalValue = factor * CDbl(times)
    BuildTimes = True
End Function

Private Sub PlaceDown(ByVal ws As Worksheet, ByVal startRow As Long, ByVal col As Long, ByVal textValue As String, ByVal squareChars As Double, ByVal pts As Double)
    Dim index As Long
    Dim cell As Range
    Dim block As Range

    If ws.Columns(col).ColumnWidth < squareChars Then
        ws.Columns(col).ColumnWidth = squareChars
    End If
    For index = 1 To Len(textValue)
        If ws.rows(startRow + index - 1).rowHeight < pts Then
            ws.rows(startRow + index - 1).rowHeight = pts
        End If
        Set cell = ws.cells(startRow + index - 1, col)
        With cell
            .numberFormat = "@"
            .value = mid$(textValue, index, 1)
            .Font.Name = "Calibri"
            .Font.Size = DIGIT_FONT
            .Font.Bold = False
            .Font.Color = RGB(INK_R, INK_G, INK_B)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .ShrinkToFit = False
            .WrapText = False
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(255, 248, 230)
        End With
    Next index
    Set block = ws.Range(ws.cells(startRow, col), ws.cells(startRow + Len(textValue) - 1, col))
    block.Borders.LineStyle = xlNone
    OutlineBlock block, RGB(36, 52, 71)
End Sub

Public Sub StepWriteBounds(ByVal startRow As Long, ByVal startCol As Long, ByRef texts() As String, ByVal textCount As Long, ByVal wantGap As Boolean, ByVal wantDown As Boolean, ByVal wantStack As Boolean, ByRef lastRow As Long, ByRef lastCol As Long)
    Dim rowIndex As Long
    Dim col As Long
    Dim index As Long
    Dim width As Long

    lastRow = startRow
    lastCol = startCol
    rowIndex = startRow
    col = startCol
    For index = 1 To textCount
        width = Len(texts(index))
        If wantDown Then
            If wantStack Then
                If rowIndex + width - 1 > lastRow Then lastRow = rowIndex + width - 1
                rowIndex = rowIndex + width
            Else
                If col + width - 1 > lastCol Then lastCol = col + width - 1
                If rowIndex > lastRow Then lastRow = rowIndex
                rowIndex = rowIndex + 1
            End If
            If wantGap And index < textCount Then rowIndex = rowIndex + 1
        Else
            If col + width - 1 > lastCol Then lastCol = col + width - 1
            col = col + width
            If wantGap And index < textCount Then col = col + 1
        End If
    Next index

End Sub

Private Sub WriteRuns(ByVal ws As Worksheet, ByVal startRow As Long, ByVal startCol As Long, ByRef texts() As String, ByVal textCount As Long, Optional ByVal wantGap As Boolean = False, Optional ByVal wantDown As Boolean = False, Optional ByVal wantStack As Boolean = False)
    Dim rowIndex As Long
    Dim col As Long
    Dim index As Long
    Dim width As Long
    Dim squareChars As Double
    Dim pts As Double
    Dim lastRow As Long
    Dim lastCol As Long
    Dim eventsWere As Boolean
    Dim screenWere As Boolean

    If textCount < 1 Then Exit Sub
    RestoreTint

    ' Compute bounding box before writing
    StepWriteBounds startRow, startCol, texts, textCount, wantGap, wantDown, wantStack, lastRow, lastCol

    If Not ConfirmWriteBounds(ws, startRow, startCol, lastRow, lastCol, "Write Steps") Then
        Exit Sub
    End If

    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    pts = CDbl(SQUARE_PX) * 72# / 96#
    squareChars = ws.Columns(FIRST_DIGIT_COL).ColumnWidth
    rowIndex = startRow
    col = startCol
    BeginJoinBatch
    For index = 1 To textCount
        width = Len(texts(index))
        If wantDown Then
            If wantStack Then
                PlaceDown ws, rowIndex, col, texts(index), squareChars, pts
                QueueVerticalOverwrite ws, rowIndex, col, texts(index)
                rowIndex = rowIndex + width
            Else
                PlaceAcross ws, rowIndex, col, texts(index), squareChars, pts
                rowIndex = rowIndex + 1
            End If
            If wantGap And index < textCount Then rowIndex = rowIndex + 1
        Else
            PlaceAcross ws, rowIndex, col, texts(index), squareChars, pts
            col = col + width
            If wantGap And index < textCount Then col = col + 1
        End If
    Next index
Cleanup:
    EndJoinBatch ws
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Private Sub PlaceAcross(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal col As Long, ByVal textValue As String, ByVal squareChars As Double, ByVal pts As Double)
    Dim lastCol As Long

    If ws.rows(rowIndex).rowHeight < pts Then
        ws.rows(rowIndex).rowHeight = pts
    End If
    For lastCol = col To col + Len(textValue) - 1
        If ws.Columns(lastCol).ColumnWidth < squareChars Then
            ws.Columns(lastCol).ColumnWidth = squareChars
        End If
    Next lastCol
    PlaceToken ws, rowIndex, col, textValue, RGB(255, 248, 230), RGB(INK_R, INK_G, INK_B), RGB(36, 52, 71)
    If mDigitColors Then
        PaintRangeDigits ws.Range(ws.cells(rowIndex, col), ws.cells(rowIndex, col + Len(textValue) - 1))
    End If
End Sub

Public Sub RotateSelection()
    Dim ws As Worksheet
    Dim pivot As Range
    Dim scan As Range
    Dim relRows() As Long
    Dim relCols() As Long
    Dim texts() As String
    Dim isFormulas() As Boolean
    Dim count As Long
    Dim index As Long
    Dim newRow As Long
    Dim newCol As Long
    Dim minRow As Long
    Dim maxRow As Long
    Dim minCol As Long
    Dim maxCol As Long
    Dim pts As Double
    Dim squareChars As Double
    Dim eventsWere As Boolean
    Dim screenWere As Boolean
    Dim destCell As Range
    Dim selectedArea As Range
    Dim topRow As Long
    Dim firstCol As Long

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set pivot = ActiveCell
    If pivot Is Nothing Then Exit Sub
    If TypeName(Selection) = "Range" Then
        If Not Intersect(Selection, pivot) Is Nothing Then
            If Selection.Cells.CountLarge > 1 Then
                If ActionSelectionAllowed(Selection, 500) Then
                    Set scan = Selection
                    ' Transposing a board range around a lower or right-hand active
                    ' cell can push it above the first row or left of column C.
                    ' Keep the transposed range anchored at the selection's top-left.
                    If IsBoardSheet(ws) Then
                        topRow = scan.Row
                        firstCol = scan.Column
                        For Each selectedArea In scan.Areas
                            If selectedArea.Row < topRow Then topRow = selectedArea.Row
                            If selectedArea.Column < firstCol Then firstCol = selectedArea.Column
                        Next selectedArea
                        Set pivot = ws.Cells(topRow, firstCol)
                    End If
                End If
            End If
        End If
    End If
    If scan Is Nothing Then Set scan = RunFromPivot(ws, pivot)
    If scan Is Nothing Then Exit Sub
    If scan.Cells.CountLarge < 2 Then Exit Sub

    RestoreTint
    count = 0
    ReDim relRows(1 To 1)
    ReDim relCols(1 To 1)
    ReDim texts(1 To 1)
    ReDim isFormulas(1 To 1)
    CollectRotateCells scan, pivot, relRows, relCols, texts, isFormulas, count
    If count < 2 Then Exit Sub

    minRow = pivot.Row + relCols(1)
    maxRow = minRow
    minCol = pivot.Column + relRows(1)
    maxCol = minCol
    For index = 1 To count
        newRow = pivot.Row + relCols(index)
        newCol = pivot.Column + relRows(index)
        If newRow < minRow Then minRow = newRow
        If newRow > maxRow Then maxRow = newRow
        If newCol < minCol Then minCol = newCol
        If newCol > maxCol Then maxCol = newCol
    Next index

    If Not ConfirmWriteBounds(ws, minRow, minCol, maxRow, maxCol, "Rotate", scan) Then
        Exit Sub
    End If

    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    BeginJoinBatch

    For index = 1 To count
        RegisterWrittenNumber ws, pivot.Row + relRows(index), pivot.Column + relCols(index), ""
        StyleEmptySquare ws.Cells(pivot.Row + relRows(index), pivot.Column + relCols(index))
    Next index

    pts = CDbl(SQUARE_PX) * 72# / 96#
    squareChars = ws.Columns(FIRST_DIGIT_COL).ColumnWidth
    For index = 1 To count
        newRow = pivot.Row + relCols(index)
        newCol = pivot.Column + relRows(index)
        If Len(texts(index)) = 0 Then
            StyleEmptySquare ws.Cells(newRow, newCol)
        Else
            If ws.Rows(newRow).RowHeight < pts Then ws.Rows(newRow).RowHeight = pts
            If ws.Columns(newCol).ColumnWidth < squareChars Then ws.Columns(newCol).ColumnWidth = squareChars
            If isFormulas(index) Then
                Set destCell = ws.Cells(newRow, newCol)
                destCell.Formula = texts(index)
                FormatResult destCell
                RegisterWrittenNumber ws, newRow, newCol, ""
            Else
                PlaceToken ws, newRow, newCol, texts(index), RGB(255, 248, 230), RGB(INK_R, INK_G, INK_B), RGB(36, 52, 71)
            End If
        End If
    Next index
    If maxRow = minRow Or maxCol = minCol Then
        With ws.Range(ws.Cells(minRow, minCol), ws.Cells(maxRow, maxCol))
            .Borders.LineStyle = xlNone
            OutlineBlock .Cells, RGB(36, 52, 71)
        End With
    End If
    EndJoinBatch ws
    If minRow = maxRow And maxCol > minCol Then
        JoinHorizontalRuns ws, ws.Range(ws.Cells(minRow, minCol), ws.Cells(maxRow, maxCol))
    End If
    ws.Range(ws.Cells(minRow, minCol), ws.Cells(maxRow, maxCol)).Select
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
    ShowSelectionRoot ws, Selection
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    EndJoinBatch ws
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Private Function RunFromPivot(ByVal ws As Worksheet, ByVal pivot As Range) As Range
    Dim rightLen As Long
    Dim downLen As Long

    rightLen = ArmLength(ws, pivot.Row, pivot.Column, False)
    downLen = ArmLength(ws, pivot.Row, pivot.Column, True)
    If rightLen < 2 And downLen < 2 Then
        Exit Function
    End If
    If rightLen >= downLen Then
        Set RunFromPivot = ws.Range(pivot, ws.cells(pivot.Row, pivot.Column + rightLen - 1))
    Else
        Set RunFromPivot = ws.Range(pivot, ws.cells(pivot.Row + downLen - 1, pivot.Column))
    End If
End Function

Private Function ArmLength(ByVal ws As Worksheet, ByVal startRow As Long, ByVal startCol As Long, ByVal down As Boolean) As Long
    Dim offset As Long
    Dim textValue As String

    offset = 0
    Do
        If down Then
            textValue = CellDigits(ws.cells(startRow + offset, startCol))
        Else
            textValue = CellDigits(ws.cells(startRow, startCol + offset))
        End If
        If offset > 0 Then
            If Not IsRunPiece(textValue) Then
                Exit Do
            End If
        ElseIf Not IsRunPiece(textValue) Then
            ArmLength = 1
            Exit Function
        End If
        offset = offset + 1
        If offset > 200 Then
            Exit Do
        End If
    Loop
    ArmLength = offset
End Function

Private Function IsRunPiece(ByVal textValue As String) As Boolean
    If Len(textValue) = 0 Then
        Exit Function
    End If
    If textValue = "x" Or textValue = "X" Or textValue = "=" Or textValue = "+" Then
        Exit Function
    End If
    IsRunPiece = True
End Function

Private Sub CollectRotateCells(ByVal scan As Range, ByVal pivot As Range, ByRef relRows() As Long, ByRef relCols() As Long, ByRef texts() As String, ByRef isFormulas() As Boolean, ByRef count As Long)
    Dim cell As Range

    count = 0
    ReDim relRows(1 To CLng(scan.Cells.CountLarge))
    ReDim relCols(1 To CLng(scan.Cells.CountLarge))
    ReDim texts(1 To CLng(scan.Cells.CountLarge))
    ReDim isFormulas(1 To CLng(scan.Cells.CountLarge))
    For Each cell In scan.Cells
        If SkipMergeDuplicate(cell) Then GoTo NextCell
        count = count + 1
        relRows(count) = cell.Row - pivot.Row
        relCols(count) = cell.Column - pivot.Column
        If IsLiveFormula(cell) Then
            texts(count) = cell.Formula
            isFormulas(count) = True
        Else
            texts(count) = CellDigits(cell)
            isFormulas(count) = False
        End If
NextCell:
    Next cell
End Sub

Public Sub ShowDropForm()
    DropPopup.Show vbModeless
End Sub

' Remove every occurrence of one digit from each selected number, including a
' joined group when only one of its cells is selected. Remaining characters stay
' left-aligned in the original span, and a multi-digit result stays joined.
Public Function DropDigitFromText(ByVal textValue As String, ByVal digitText As String) As String
    Dim i As Long
    Dim ch As String
    Dim result As String
    Dim digitsLeft As Long

    For i = 1 To Len(textValue)
        ch = Mid$(textValue, i, 1)
        If ch <> digitText Then result = result & ch
        If IsDigitChar(ch) And ch <> digitText Then digitsLeft = digitsLeft + 1
    Next i
    If digitsLeft = 0 Then
        DropDigitFromText = ""
    Else
        DropDigitFromText = result
    End If
End Function

Public Sub DropDigit(ByVal digitText As String)
    Dim ws As Worksheet
    Dim target As Range
    Dim scan As Range
    Dim cells() As Range
    Dim cellCount As Long
    Dim i As Long
    Dim runStart As Long
    Dim eventsWere As Boolean
    Dim screenWere As Boolean
    Dim resultRange As Range

    If Len(digitText) <> 1 Or Not IsDigitChar(digitText) Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Not ActionSelectionAllowed(Selection, 2000) Then Exit Sub
    Set target = Selection
    Set ws = target.Worksheet
    RestoreTint
    PruneJoinGroups
    Set scan = PopulatedCells(target)
    If scan Is Nothing Then Exit Sub
    Set scan = ExpandJoinedRange(scan, True)
    OrderedCells scan, cells, cellCount
    If cellCount < 1 Then Exit Sub

    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    runStart = 1
    For i = 2 To cellCount
        If Not DropRunContinues(cells(i - 1), cells(i)) Then
            DropOneRun ws, cells, runStart, i - 1, digitText, resultRange
            runStart = i
        End If
    Next i
    DropOneRun ws, cells, runStart, cellCount, digitText, resultRange
    PruneJoinGroups

    Application.ScreenUpdating = screenWere
    Application.EnableEvents = eventsWere
    If Not resultRange Is Nothing Then
        resultRange.Select
        ShowSelectionRoot ws, resultRange
    Else
        ShowSelectionRoot ws, target
    End If
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Private Function DropCellKind(ByVal cell As Range) As String
    Dim t As String

    If SkipMergeDuplicate(cell) Then Exit Function
    t = Trim$(CellDigits(cell))
    If Len(t) = 0 Then Exit Function
    If Len(t) = 1 And (IsDigitChar(t) Or t = "+" Or t = "-" Or t = ".") Then
        DropCellKind = "part"
    ElseIf AmnroModel.IsSignedNumberString(t) Then
        DropCellKind = "whole"
    End If
End Function

Private Function DropRunContinues(ByVal previousCell As Range, ByVal cell As Range) As Boolean
    If DropCellKind(previousCell) <> "part" Then Exit Function
    If DropCellKind(cell) <> "part" Then Exit Function
    If cell.Row <> previousCell.Row Then Exit Function
    If cell.Column <> previousCell.Column + 1 Then Exit Function
    If CellDigits(cell) = "+" Or CellDigits(cell) = "-" Then Exit Function
    If CellDigits(cell) = "." And InStr(DropCellKind(previousCell), ".") > 0 Then Exit Function
    DropRunContinues = True
End Function

Private Sub DropOneRun(ByVal ws As Worksheet, ByRef cells() As Range, ByVal firstIndex As Long, ByVal lastIndex As Long, ByVal digitText As String, ByRef resultRange As Range)
    Dim i As Long
    Dim textValue As String
    Dim result As String
    Dim startCol As Long
    Dim span As Long
    Dim piece As String
    Dim outCount As Long
    Dim cell As Range

    If DropCellKind(cells(firstIndex)) = "" Then Exit Sub
    For i = firstIndex To lastIndex
        textValue = textValue & Trim$(CellDigits(cells(i)))
    Next i
    result = DropDigitFromText(textValue, digitText)
    If result = textValue Then
        If resultRange Is Nothing Then
            Set resultRange = ws.Range(cells(firstIndex), cells(lastIndex))
        Else
            Set resultRange = Union(resultRange, ws.Range(cells(firstIndex), cells(lastIndex)))
        End If
        Exit Sub
    End If

    startCol = cells(firstIndex).Column
    span = cells(lastIndex).Column - startCol + 1
    If firstIndex = lastIndex And Len(Trim$(CellDigits(cells(firstIndex)))) > 1 Then
        Set cell = cells(firstIndex)
        If Len(result) = 0 Then
            StyleEmptySquare cell
        Else
            cell.NumberFormat = "@"
            cell.Value = result
        End If
        RegisterWrittenNumber ws, cell.Row, cell.Column, ""
    Else
        For i = 1 To span
            Set cell = ws.Cells(cells(firstIndex).Row, startCol + i - 1)
            If i <= Len(result) Then
                piece = Mid$(result, i, 1)
                cell.NumberFormat = "@"
                cell.Value = piece
                cell.Font.Name = "Calibri"
                cell.Font.Size = DIGIT_FONT
                cell.Font.Bold = False
                cell.HorizontalAlignment = xlCenter
                cell.VerticalAlignment = xlCenter
                cell.ShrinkToFit = False
                outCount = outCount + 1
            Else
                StyleEmptySquare cell
            End If
        Next i
        RegisterWrittenNumber ws, cells(firstIndex).Row, startCol, result
    End If

    If Len(result) > 0 Then
        If firstIndex = lastIndex And Len(Trim$(textValue)) > 1 Then
            Set cell = cells(firstIndex)
            If resultRange Is Nothing Then
                Set resultRange = cell
            Else
                Set resultRange = Union(resultRange, cell)
            End If
        Else
            Set cell = ws.Range(ws.Cells(cells(firstIndex).Row, startCol), ws.Cells(cells(firstIndex).Row, startCol + Len(result) - 1))
            If resultRange Is Nothing Then
                Set resultRange = cell
            Else
                Set resultRange = Union(resultRange, cell)
            End If
        End If
    End If
End Sub

Public Sub InstallCellMenu()
    Dim bar As Object
    Dim menu As Object
    Dim copyMenu As Object

    On Error GoTo MenuFailed
    RemoveCellMenu
    Set bar = Application.CommandBars("Cell")
    Set menu = bar.Controls.Add(Type:=10, Temporary:=True)
    menu.Caption = "Arithmetic"
    menu.Tag = "AmnroArithmetic"
    menu.BeginGroup = True
    AddMenuButton menu, "Facts  Ctrl+Shift+F", "DigitBoard.ToggleOverlay"
    AddMenuButton menu, "Invert +/-", "DigitBoard.ToggleSign"
    AddMenuButton menu, "Opposite", "DigitBoard.ToggleOppos"
    AddMenuButton menu, "Reverse", "DigitBoard.ReverseDigits"
    AddMenuButton menu, "Join digits", "DigitBoard.JoinSelectedDigits"
    AddMenuButton menu, "Split digits", "DigitBoard.SplitSelectedDigits"
    AddMenuButton menu, "Rotate", "DigitBoard.RotateSelection"
    AddMenuButton menu, "Add x", "DigitBoard.RepeatAdd"
    AddMenuButton menu, "Times", "DigitBoard.StepMultiply"
    AddMenuButton menu, "Write sum below", "DigitBoard.WriteSelectedSum"
    AddMenuButton menu, "Write product below", "DigitBoard.WriteSelectedProduct"
    AddMenuButton menu, "Clear", "DigitBoard.ClearSelected"
    AddMenuButton menu, "Drop digit", "DigitBoard.ShowDropForm"
    Set copyMenu = menu.Controls.Add(Type:=10, Temporary:=True)
    copyMenu.Caption = "Copy"
    copyMenu.Tag = "AmnroArithmetic"
    AddMenuButton copyMenu, "Number", "DigitBoard.CopyNumberCommand"
    AddMenuButton copyMenu, "Sum", "DigitBoard.CopySumCommand"
    AddMenuButton copyMenu, "Gauss", "DigitBoard.CopyGaussCommand"
    AddMenuButton copyMenu, "Letters", "DigitBoard.CopyLettersCommand"
    AddMenuButton copyMenu, "All", "DigitBoard.CopyAllCommand"
    AddMenuButton menu, "Colors", "DigitBoard.ToggleDigitColors"
    AddMenuButton menu, "Root tint", "DigitBoard.ToggleRootTint"
    AddMenuButton menu, "Letter tint", "DigitBoard.ToggleLetterTint"
    AddMenuButton menu, "Letter level", "DigitBoard.CycleLetterLevel"
    InstallOverlayKey
    Exit Sub
MenuFailed:
    SetStatusText ""
End Sub

Public Sub RemoveCellMenu()
    Dim bar As Object
    Dim index As Long

    On Error GoTo RemoveFailed
    RemoveOverlayKey
    Set bar = Application.CommandBars("Cell")
    For index = bar.Controls.count To 1 Step -1
        If bar.Controls(index).Tag = "AmnroArithmetic" Or bar.Controls(index).Caption = "Arithmetic" Then
            bar.Controls(index).Delete
        End If
    Next index
    Exit Sub
RemoveFailed:
End Sub

Private Sub AddMenuButton(ByVal parentMenu As Object, ByVal captionText As String, ByVal actionName As String)
    Dim button As Object

    Set button = parentMenu.Controls.Add(Type:=1, Temporary:=True)
    button.Caption = captionText
    button.OnAction = actionName
    button.Tag = "AmnroArithmetic"
End Sub

Public Sub CopyNumberCommand()
    RefreshFactsThenCopy "number"
End Sub

Public Sub CopySumCommand()
    RefreshFactsThenCopy "sum"
End Sub

Public Sub CopyStepCommand()
    RefreshFactsThenCopy "step"
End Sub

Public Sub CopyRootCommand()
    RefreshFactsThenCopy "root"
End Sub

Public Sub CopyOpposCommand()
    RefreshFactsThenCopy "oppos"
End Sub

Public Sub CopyGaussCommand()
    RefreshFactsThenCopy "gauss"
End Sub

Public Sub CopyLettersCommand()
    RefreshFactsThenCopy "letters"
End Sub

Public Sub CopyAllCommand()
    RefreshFactsThenCopy "all"
End Sub

Private Sub RefreshFactsThenCopy(ByVal which As String)
    Dim ws As Worksheet
    Dim textValue As String

    If TypeName(ActiveSheet) <> "Worksheet" Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If Selection Is Nothing Then
        SetStatusText "Nothing to copy"
        Exit Sub
    End If
    ShowSelectionRoot ws, Selection
    textValue = PieceText(which)
    If Len(textValue) = 0 Then
        SetStatusText "Nothing to copy"
        ReturnFocusToSheet
        Exit Sub
    End If
    If Not PutClipboard(textValue) Then
        SetStatusText "Could not copy"
        ReturnFocusToSheet
        Exit Sub
    End If
    SetStatusText "Copied " & which
    ReturnFocusToSheet
End Sub

Private Sub RememberPieces(ByVal numberText As String, ByVal sumLine As String, ByVal steps As String, ByVal rootText As String, ByVal opposLine As String, ByVal gaussLine As String, ByVal letterLine As String, Optional ByVal letterLineFull As String = "")
    mPieceNumber = numberText
    mPieceSum = sumLine
    mPieceStep = steps
    mPieceRoot = rootText
    mPieceOppos = opposLine
    mPieceGauss = gaussLine
    mPieceLetters = letterLine
    If Len(letterLineFull) > 0 Then
        mPieceLettersFull = letterLineFull
    Else
        mPieceLettersFull = letterLine
    End If
End Sub

Private Function PieceText(ByVal which As String) As String
    Select Case LCase$(which)
        Case "sum"
            PieceText = mPieceSum
        Case "step"
            PieceText = mPieceStep
        Case "root"
            PieceText = mPieceRoot
        Case "oppos"
            PieceText = mPieceOppos
        Case "number"
            PieceText = mPieceNumber
        Case "gauss"
            PieceText = mPieceGauss
        Case "letters"
            PieceText = Replace$(mPieceLettersFull, vbTab, " | ")
        Case "all"
            PieceText = AllPieces()
        Case Else
            PieceText = ""
    End Select
End Function

Private Function AllPieces() As String
    Dim textValue As String

    textValue = AppendPiece(textValue, mPieceNumber, "number ")
    textValue = AppendPiece(textValue, mPieceSum, "")
    textValue = AppendPiece(textValue, mPieceStep, "")
    textValue = AppendPiece(textValue, mPieceRoot, "root ")
    textValue = AppendPiece(textValue, mPieceOppos, "")
    textValue = AppendPiece(textValue, mPieceGauss, "")
    textValue = AppendPiece(textValue, Replace$(mPieceLetters, vbTab, " | "), "")
    AllPieces = textValue
End Function

Private Function AppendPiece(ByVal current As String, ByVal extra As String, ByVal prefix As String) As String
    If Len(extra) = 0 Then
        AppendPiece = current
        Exit Function
    End If
    If Len(current) = 0 Then
        AppendPiece = prefix & extra
    Else
        AppendPiece = current & vbCrLf & prefix & extra
    End If
End Function

Public Function PutClipboard(ByVal textValue As String) As Boolean
    Dim hMem As LongPtr
    Dim pMem As LongPtr
    Dim tries As Long
    Dim opened As Long

    If Len(textValue) = 0 Then
        Exit Function
    End If
    Application.CutCopyMode = False
    hMem = GlobalAlloc(GMEM_MOVEABLE, (Len(textValue) + 1) * 2)
    If hMem = 0 Then
        Exit Function
    End If
    pMem = GlobalLock(hMem)
    If pMem = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    lstrcpyW pMem, StrPtr(textValue)
    GlobalUnlock hMem
    For tries = 1 To 8
        opened = OpenClipboard(0)
        If opened <> 0 Then
            Exit For
        End If
        Sleep 20
    Next tries
    If opened = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(CF_UNICODETEXT, hMem) = 0 Then
        CloseClipboard
        GlobalFree hMem
        Exit Function
    End If
    CloseClipboard
    PutClipboard = True
End Function

Public Sub HideRootOverlay()
    Dim frm As Object

    For Each frm In VBA.UserForms
        If StrComp(frm.Name, "RootPopup", vbTextCompare) = 0 Then
            Unload frm
            Exit Sub
        End If
    Next frm
End Sub


Private Sub OrderedCells(ByVal scan As Range, ByRef cellsOut() As Range, ByRef cellCount As Long)
    Dim ws As Worksheet
    Dim area As Range
    Dim rowPart As Range
    Dim cell As Range
    Dim rowMin As Long
    Dim rowMax As Long
    Dim r As Long
    Dim cap As Long
    Dim rows() As Long
    Dim cols() As Long

    cellCount = 0
    cap = 64
    ReDim cellsOut(1 To cap)
    If scan Is Nothing Then Exit Sub
    Set ws = scan.Worksheet
    If IsLargeScan(scan) Then
        ReadPopulatedCoordinates scan, rows, cols, cellCount
        If cellCount > 0 Then
            ReDim cellsOut(1 To cellCount)
        Else
            ReDim cellsOut(1 To 1)
        End If
        For r = 1 To cellCount
            Set cellsOut(r) = ws.Cells(rows(r), cols(r))
        Next r
        Exit Sub
    End If
    For Each area In scan.Areas
        If rowMin = 0 Or area.Row < rowMin Then rowMin = area.Row
        If area.Row + area.Rows.Count - 1 > rowMax Then rowMax = area.Row + area.Rows.Count - 1
    Next area
    For r = rowMin To rowMax
        Set rowPart = Intersect(scan, ws.Rows(r))
        If Not rowPart Is Nothing Then
            For Each cell In rowPart.Cells
                cellCount = cellCount + 1
                If cellCount > cap Then
                    cap = cap * 2
                    ReDim Preserve cellsOut(1 To cap)
                End If
                Set cellsOut(cellCount) = cell
            Next cell
        End If
    Next r
    If cellCount > 0 Then
        ReDim Preserve cellsOut(1 To cellCount)
    End If
End Sub

Private Function IsLargeScan(ByVal scan As Range) As Boolean
    If scan Is Nothing Then Exit Function
    IsLargeScan = (scan.Cells.CountLarge > SPARSE_SCAN_LIMIT) Or (scan.Areas.Count > 8)
End Function

Private Function ActionSelectionAllowed(ByVal target As Range, ByVal previousLimit As Long) As Boolean
    If target Is Nothing Then Exit Function
    If target.Cells.CountLarge <= previousLimit Then
        ActionSelectionAllowed = True
    ElseIf IsBoardSheet(target.Worksheet) Then
        ActionSelectionAllowed = (target.Cells.CountLarge <= BoardSelectionLimit())
    End If
End Function

Private Function HasScanValue(ByRef v As Variant) As Boolean
    If IsError(v) Then
        HasScanValue = True
    ElseIf IsEmpty(v) Then
        HasScanValue = False
    ElseIf VarType(v) = vbString Then
        HasScanValue = (Len(Trim$(v)) > 0)
    Else
        HasScanValue = True
    End If
End Function

Private Sub GrowLong(ByRef items() As Long, ByVal capacity As Long)
    ReDim Preserve items(1 To capacity)
End Sub

' Read large selections in bulk and retain only cells that contain data.
Private Sub ReadPopulatedCoordinates(ByVal scan As Range, ByRef rowList() As Long, ByRef colList() As Long, ByRef n As Long)
    Dim limited As Range
    Dim area As Range
    Dim vals As Variant
    Dim v As Variant
    Dim r As Long
    Dim c As Long
    Dim cap As Long
    Dim i As Long
    Dim kept As Long
    Dim baseRow As Long
    Dim baseCol As Long
    Dim nr As Long
    Dim nc As Long

    n = 0
    cap = 64
    ReDim rowList(1 To cap)
    ReDim colList(1 To cap)
    If scan Is Nothing Then Exit Sub
    Set limited = Intersect(scan, scan.Worksheet.UsedRange)
    If limited Is Nothing Then Exit Sub
    For Each area In limited.Areas
        baseRow = area.Row - 1
        baseCol = area.Column - 1
        nr = area.Rows.Count
        nc = area.Columns.Count
        vals = area.Value2
        For r = 1 To nr
            For c = 1 To nc
                If IsArray(vals) Then
                    v = vals(r, c)
                Else
                    v = vals
                End If
                If HasScanValue(v) Then
                    n = n + 1
                    If n > cap Then
                        cap = cap * 2
                        GrowLong rowList, cap
                        GrowLong colList, cap
                    End If
                    rowList(n) = baseRow + r
                    colList(n) = baseCol + c
                End If
            Next c
        Next r
    Next area
    If limited.Areas.Count > 1 And n > 1 Then
        AmnroModel.SortCellCoordinates rowList, colList, n
        kept = 1
        For i = 2 To n
            If rowList(i) <> rowList(kept) Or colList(i) <> colList(kept) Then
                kept = kept + 1
                rowList(kept) = rowList(i)
                colList(kept) = colList(i)
            End If
        Next i
        n = kept
    End If
End Sub

Private Function CombineRanges(ByVal pieces As Collection) As Range
    Dim current As Collection
    Dim nextPieces As Collection
    Dim combined As Range
    Dim i As Long

    If pieces.Count = 0 Then Exit Function
    Set current = pieces
    Do While current.Count > 1
        Set nextPieces = New Collection
        For i = 1 To current.Count Step 2
            If i < current.Count Then
                Set combined = Application.Union(current(i), current(i + 1))
                nextPieces.Add combined
            Else
                nextPieces.Add current(i)
            End If
        Next i
        Set current = nextPieces
    Loop
    Set CombineRanges = current(1)
End Function

Private Function PopulatedCells(ByVal scan As Range) As Range
    Dim rowList() As Long
    Dim colList() As Long
    Dim n As Long
    Dim i As Long
    Dim startIndex As Long
    Dim pieces As Collection
    Dim ws As Worksheet

    If scan Is Nothing Then Exit Function
    If Not IsLargeScan(scan) Then
        Set PopulatedCells = scan
        Exit Function
    End If
    ReadPopulatedCoordinates scan, rowList, colList, n
    If n < 1 Then Exit Function
    Set ws = scan.Worksheet
    Set pieces = New Collection
    startIndex = 1
    For i = 1 To n
        If i = n Then
            pieces.Add ws.Range(ws.Cells(rowList(startIndex), colList(startIndex)), ws.Cells(rowList(i), colList(i)))
        ElseIf rowList(i + 1) <> rowList(i) Or colList(i + 1) <> colList(i) + 1 Then
            pieces.Add ws.Range(ws.Cells(rowList(startIndex), colList(startIndex)), ws.Cells(rowList(i), colList(i)))
            startIndex = i + 1
        End If
    Next i
    Set PopulatedCells = CombineRanges(pieces)
End Function

Private Function SkipMergeDuplicate(ByVal cell As Range) As Boolean
    If Not cell.MergeCells Then
        SkipMergeDuplicate = False
        Exit Function
    End If
    SkipMergeDuplicate = cell.Address <> cell.MergeArea.cells(1, 1).Address
End Function

Private Function CellDigits(ByVal cell As Range) As String
    If IsError(cell.value) Then
        Exit Function
    End If
    If IsEmpty(cell.value) Then
        Exit Function
    End If
    If VarType(cell.value) = vbString Then
        CellDigits = Trim$(CStr(cell.value))
    ElseIf IsNumeric(cell.value) Then
        CellDigits = Trim$(Str$(cell.value))
    Else
        CellDigits = Trim$(CStr(cell.text))
    End If
End Function


Private Function JoinDigits(ByVal digits As String, ByRef total As Long) As String
    Dim index As Long
    Dim shown As Long
    Dim parts As String
    Dim ch As String

    total = 0
    shown = 0
    For index = 1 To Len(digits)
        ch = mid$(digits, index, 1)
        total = total + (Asc(ch) - Asc("0"))
        If shown < 12 Then
            If Len(parts) > 0 Then
                parts = parts & " + "
            End If
            parts = parts & ch
            shown = shown + 1
        End If
    Next index
    If Len(digits) > 12 Then
        parts = parts & " + ..."
    End If
    JoinDigits = parts & " = " & CStr(total)
End Function

Private Function ReductionSteps(ByVal value As Long) As String
    Dim textValue As String
    Dim steps As String
    Dim line As String
    Dim total As Long

    textValue = CStr(value)
    Do While Len(textValue) > 1
        line = JoinDigits(textValue, total)
        If Len(steps) > 0 Then
            steps = steps & vbCrLf
        End If
        steps = steps & line
        textValue = CStr(total)
    Loop
    ReductionSteps = steps
End Function


Private Function SingleDigit(ByVal cell As Range) As Long
    Dim value As Long

    SingleDigit = -1
    If Not TrySigned(cell, value) Then
        Exit Function
    End If
    If Abs(value) > 9 Then
        Exit Function
    End If
    SingleDigit = Abs(value)
End Function

Private Function OpposFacts(ByVal digits As String, ByVal rootValue As Long) As String
    Dim index As Long
    Dim digit As Long
    Dim oppos As Long
    Dim pairs As String
    Dim ch As String

    For index = 1 To Len(digits)
        ch = mid$(digits, index, 1)
        digit = Asc(ch) - Asc("0")
        oppos = 9 - digit
        If Len(pairs) > 0 Then
            pairs = pairs & ", "
        End If
        pairs = pairs & ch & "=" & CStr(oppos)
        If index = 12 And Len(digits) > 12 Then
            pairs = pairs & ", ..."
            Exit For
        End If
    Next index
    OpposFacts = "oppos " & pairs & vbCrLf & "root oppos " & CStr(rootValue) & "=" & CStr(9 - rootValue)
End Function


Private Function LetterGridTokens(ByRef tokens() As String, ByVal count As Long, ByVal capOverlay As Boolean) As String
    Dim shown As Long
    Dim extra As Long
    Dim index As Long
    Dim rootVal As Long
    Dim headers As String
    Dim enRow As String
    Dim grRow As String
    Dim heRow As String
    Dim digitsOnly As String
    Dim dr As Variant

    If count < 1 Then Exit Function
    shown = count
    extra = 0
    If capOverlay And shown > 8 Then
        extra = shown - 8
        shown = 8
    End If
    headers = " "
    enRow = "EN"
    grRow = "GR"
    heRow = "HE"
    For index = 1 To shown
        headers = headers & vbTab & tokens(index)
        digitsOnly = AmnroModel.ExtractUnsignedDigits(tokens(index))
        If Len(digitsOnly) = 0 Then
            rootVal = 0
        Else
            dr = AmnroModel.DRoot(digitsOnly)
            If IsError(dr) Then
                rootVal = 0
            Else
                rootVal = CLng(dr)
            End If
        End If
        ' Rule: 0 shows the same letters as 9 (handled by AmnroModel.AlphabetLettersForRoot)
        enRow = enRow & vbTab & Replace$(AmnroModel.AlphabetLettersForRoot("English", rootVal), ", ", " ")
        grRow = grRow & vbTab & Replace$(AmnroModel.AlphabetLettersForRoot("Greek", rootVal), ", ", " ")
        heRow = heRow & vbTab & Replace$(AmnroModel.AlphabetLettersForRoot("Hebrew", rootVal), ", ", " ")
    Next index
    If extra > 0 Then
        headers = headers & vbTab & "+" & CStr(extra)
    End If
    LetterGridTokens = headers & vbCrLf & enRow & vbCrLf & grRow & vbCrLf & heRow
End Function


Private Function EnglishLetters(ByVal root As Long) As String
    Dim alphabet As String
    Dim index As Long
    Dim result As String

    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    For index = 1 To Len(alphabet)
        If DigitalRoot(index) = root Then
            If Len(result) > 0 Then
                result = result & ", "
            End If
            result = result & mid$(alphabet, index, 1)
        End If
    Next index
    EnglishLetters = result
End Function

Private Function NamedLetters(ByVal names As String, ByVal root As Long) As String
    Dim parts() As String
    Dim index As Long
    Dim result As String

    parts = Split(names, ",")
    For index = 0 To UBound(parts)
        If DigitalRoot(index + 1) = root Then
            If Len(result) > 0 Then
                result = result & ", "
            End If
            result = result & Trim$(parts(index))
        End If
    Next index
    NamedLetters = result
End Function

Private Function GreekNames() As String
    GreekNames = ChrW(913) & "," & ChrW(914) & "," & ChrW(915) & "," & ChrW(916) & "," & ChrW(917) & "," & ChrW(918) & "," & ChrW(919) & "," & ChrW(920) & "," & ChrW(921) & "," & ChrW(922) & "," & ChrW(923) & "," & ChrW(924) & "," & ChrW(925) & "," & ChrW(926) & "," & ChrW(927) & "," & ChrW(928) & "," & ChrW(929) & "," & ChrW(931) & "," & ChrW(932) & "," & ChrW(933) & "," & ChrW(934) & "," & ChrW(935) & "," & ChrW(936) & "," & ChrW(937)
End Function

Private Function HebrewNames() As String
    HebrewNames = HChar(1488) & "," & HChar(1489) & "," & HChar(1490) & "," & HChar(1491) & "," & HChar(1492) & "," & HChar(1493) & "," & HChar(1494) & "," & HChar(1495) & "," & HChar(1496) & "," & HChar(1497) & "," & HChar(1499) & "," & HChar(1500) & "," & HChar(1502) & "," & HChar(1504) & "," & HChar(1505) & "," & HChar(1506) & "," & HChar(1508) & "," & HChar(1510) & "," & HChar(1511) & "," & HChar(1512) & "," & HChar(1513) & "," & HChar(1514)
End Function

Private Function HChar(ByVal code As Long) As String
    HChar = ChrW(8206) & ChrW(code)
End Function

Private Function DigitalRoot(ByVal digitSum As Long) As Long
    If digitSum <= 0 Then
        DigitalRoot = 0
        Exit Function
    End If
    DigitalRoot = 1 + ((digitSum - 1) Mod 9)
End Function


Public Function DigitColorsOn() As Boolean
    DigitColorsOn = mDigitColors
End Function

Public Sub ToggleRootTint()
    mRootTint = Not mRootTint
    If mRootTint Then
        mLetterTint = False
        SetStatusText "Root tint on"
    Else
        RestoreTint
        SetStatusText "Root tint off"
    End If
    RefreshTint
End Sub

Public Sub ToggleLetterTint()
    mLetterTint = Not mLetterTint
    If mLetterTint Then
        mRootTint = False
        If mLetterLevel < 1 Then
            mLetterLevel = 3
        End If
        SetStatusText "Letter tint on (level " & CStr(mLetterLevel) & ")"
    Else
        RestoreTint
        SetStatusText "Letter tint off"
    End If
    RefreshTint
End Sub

Public Sub CycleLetterLevel()
    If mLetterLevel < 1 Then
        mLetterLevel = 3
    End If
    mLetterLevel = mLetterLevel + 1
    If mLetterLevel > 3 Then
        mLetterLevel = 1
    End If
    SetStatusText "Letter level " & CStr(mLetterLevel)
    RefreshTint
End Sub

Private Sub RefreshTint()
    If TypeName(ActiveSheet) = "Worksheet" Then
        If TypeName(Selection) = "Range" Then
            ShowSelectionRoot ActiveSheet, Selection
            Exit Sub
        End If
    End If
    RestoreTint
End Sub

Private Sub ApplyTint(ByVal scan As Range, ByVal rootValue As Long)
    Dim backColor As Long
    Dim textColor As Long
    Dim tintScan As Range

    If scan Is Nothing Then
        Exit Sub
    End If
    Set tintScan = PopulatedCells(scan)
    If tintScan Is Nothing Then Exit Sub
    If Not ActionSelectionAllowed(tintScan, 2000) Then
        Exit Sub
    End If
    SnapshotTint tintScan
    If mLetterTint Then
        PaintLetterTint tintScan
    Else
        DigitScheme rootValue, backColor, textColor
        PaintTint tintScan, backColor, textColor, ""
    End If
End Sub

Private Function IsSpilledCell(ByVal cell As Range) As Boolean
    Dim hasSpill As Boolean

    On Error Resume Next
    hasSpill = cell.HasSpill
    On Error GoTo 0
    IsSpilledCell = hasSpill
End Function

Public Sub DropTintCells(ByVal ws As Worksheet, ByVal target As Range)
    Dim i As Long
    Dim c As Range

    If mTintCount < 1 Then Exit Sub
    If ws Is Nothing Or target Is Nothing Then Exit Sub
    If StrComp(ws.Name, mTintSheet, vbTextCompare) <> 0 Then Exit Sub
    For i = 1 To mTintCount
        If Len(mTintAddrs(i)) > 0 Then
            On Error Resume Next
            Set c = ws.Range(mTintAddrs(i))
            On Error GoTo 0
            If Not c Is Nothing Then
                If Not Intersect(c, target) Is Nothing Then
                    mTintAddrs(i) = ""
                End If
            End If
            Set c = Nothing
        End If
    Next i
End Sub

Private Sub SnapshotTint(ByVal scan As Range)
    Dim cell As Range
    Dim index As Long
    Dim capacity As Long
    Dim eventsWere As Boolean
    Dim fVal As Variant

    ClearTintStore
    mTintSheet = scan.Worksheet.Name
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    capacity = CLng(scan.Cells.CountLarge)
    If capacity < 1 Then capacity = 1
    ReDim mTintAddrs(1 To capacity)
    ReDim mTintFormulas(1 To capacity)
    ReDim mTintNumFmt(1 To capacity)
    ReDim mTintBack(1 To capacity)
    ReDim mTintFont(1 To capacity)
    For Each cell In scan.Cells
        If IsSpilledCell(cell) Then GoTo NextSnap
        index = index + 1
        mTintAddrs(index) = cell.Address(False, False)
        On Error Resume Next
        fVal = cell.Formula2
        If Err.Number <> 0 Then
            Err.Clear
            fVal = cell.Formula
        End If
        On Error GoTo Cleanup
        mTintFormulas(index) = fVal
        mTintNumFmt(index) = CStr(cell.NumberFormat)
        mTintBack(index) = cell.Interior.Color
        mTintFont(index) = cell.Font.Color
NextSnap:
    Next cell
    mTintCount = index
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Sub PaintTint(ByVal scan As Range, ByVal backColor As Long, ByVal textColor As Long, ByVal letterText As String)
    Dim cell As Range
    Dim eventsWere As Boolean

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For Each cell In scan.Cells
        If Not IsSpilledCell(cell) And Len(CellDigits(cell)) > 0 Then
            cell.Interior.Pattern = xlSolid
            cell.Interior.Color = backColor
            cell.Font.Color = textColor
            If Len(letterText) > 0 Then
                cell.NumberFormat = Chr$(34) & letterText & Chr$(34) & ";" & Chr$(34) & letterText & Chr$(34) & ";" & Chr$(34) & letterText & Chr$(34) & ";" & Chr$(34) & letterText & Chr$(34)
            End If
        End If
    Next cell
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Public Sub RestoreTint()
    Dim ws As Worksheet
    Dim index As Long
    Dim eventsWere As Boolean
    Dim c As Range

    If mTintCount < 1 Then Exit Sub
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(mTintSheet)
    On Error GoTo 0
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    If Not ws Is Nothing Then
        For index = 1 To mTintCount
            If Len(mTintAddrs(index)) > 0 Then
                On Error Resume Next
                Set c = ws.Range(mTintAddrs(index))
                If Not c Is Nothing Then
                    c.NumberFormat = mTintNumFmt(index)
                    c.Interior.Pattern = xlSolid
                    c.Interior.Color = mTintBack(index)
                    c.Font.Color = mTintFont(index)
                End If
                Set c = Nothing
                On Error GoTo Cleanup
            End If
        Next index
    End If
Cleanup:
    Application.EnableEvents = eventsWere
    ClearTintStore
End Sub

Private Sub ClearTintStore()
    mTintCount = 0
    mTintSheet = ""
    Erase mTintAddrs
    Erase mTintFormulas
    Erase mTintNumFmt
    Erase mTintBack
    Erase mTintFont
End Sub

Private Sub PaintLetterTint(ByVal scan As Range)
    Dim cell As Range
    Dim eventsWere As Boolean
    Dim raw As String
    Dim digitsOnly As String
    Dim digit As Long
    Dim backColor As Long
    Dim textColor As Long
    Dim letterText As String
    Dim fmt As String

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For Each cell In scan.Cells
        If Not IsSpilledCell(cell) Then
            raw = Trim$(CellDigits(cell))
            If AmnroModel.IsSignedNumberString(raw) Then
                digitsOnly = AmnroModel.ExtractUnsignedDigits(raw)
                If Len(digitsOnly) > 0 Then
                    digit = CLng(AmnroModel.DRoot(digitsOnly))
                    DigitScheme digit, backColor, textColor
                    cell.Interior.Pattern = xlSolid
                    cell.Interior.Color = backColor
                    cell.Font.Color = textColor
                    letterText = LetterForValue(digit)
                    If Len(letterText) > 0 Then
                        fmt = Chr$(34) & letterText & Chr$(34)
                        cell.NumberFormat = fmt & ";" & fmt & ";" & fmt & ";" & fmt
                    End If
                End If
            End If
        End If
    Next cell
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Function LetterForValue(ByVal value As Long) As String
    Dim lvl As Long

    lvl = mLetterLevel
    If lvl < 1 Then lvl = 1
    ' Rule: 0 maps to 9 (handled inside AmnroModel.AlphabetLetterAtLevel)
    LetterForValue = AmnroModel.AlphabetLetterAtLevel("English", value, lvl)
End Function

Public Sub ToggleDigitColors()
    Dim ws As Worksheet
    Dim eventsWere As Boolean
    Dim screenWere As Boolean

    mDigitColors = Not mDigitColors
    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    For Each ws In ThisWorkbook.Worksheets
        If IsBoardSheet(ws) Then
            ApplyBoardDigitCF ws, mDigitColors
        End If
    Next ws
    RootPopup.SetColorMode mDigitColors
Cleanup:
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Private Sub ApplyBoardDigitCF(ByVal ws As Worksheet, ByVal useColor As Boolean)
    Dim grid As Range
    Dim digit As Long
    Dim backColor As Long
    Dim textColor As Long
    Dim fc As FormatCondition
    Dim fml As String

    Set grid = BoardRange(ws)
    grid.FormatConditions.Delete
    If Not useColor Then Exit Sub
    For digit = 0 To 9
        DigitScheme digit, backColor, textColor
        fml = "=OR(B3=" & CStr(digit) & ",B3=" & Chr$(34) & CStr(digit) & Chr$(34) & ")"
        Set fc = grid.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
        fc.Interior.Color = backColor
        fc.Font.Color = textColor
    Next digit
End Sub

Private Sub PaintSheetDigits(ByVal ws As Worksheet, ByVal useColor As Boolean)
    PaintRangeDigits ws.UsedRange, useColor
End Sub

Private Sub PaintRangeDigits(ByVal scan As Range, Optional ByVal useColor As Boolean = True)
    Dim cell As Range
    Dim digit As Long
    Dim eventsWere As Boolean

    If scan Is Nothing Then
        Exit Sub
    End If
    Set scan = PopulatedCells(scan)
    If scan Is Nothing Then Exit Sub
    eventsWere = Application.EnableEvents
    Application.EnableEvents = False
    For Each cell In scan.cells
        digit = SingleDigit(cell)
        If digit >= 0 Then
            If useColor Then
                ApplyDigitColor cell, digit
            Else
                cell.Interior.Pattern = xlSolid
                cell.Interior.Color = RGB(255, 248, 230)
                cell.Font.Color = RGB(INK_R, INK_G, INK_B)
            End If
        End If
    Next cell
    Application.EnableEvents = eventsWere
End Sub


Private Sub ApplyDigitColor(ByVal cell As Range, ByVal digit As Long)
    Dim backColor As Long
    Dim textColor As Long

    DigitScheme digit, backColor, textColor
    cell.Interior.Pattern = xlSolid
    cell.Interior.Color = backColor
    cell.Font.Color = textColor
End Sub

Private Sub DigitScheme(ByVal digit As Long, ByRef backColor As Long, ByRef textColor As Long)
    Select Case digit
        Case 0
            backColor = RGB(255, 255, 255)
            textColor = RGB(0, 0, 0)
        Case 9
            backColor = RGB(0, 0, 0)
            textColor = RGB(255, 255, 255)
        Case 1
            backColor = RGB(204, 24, 48)
            textColor = RGB(210, 160, 255)
        Case 8
            backColor = RGB(150, 70, 210)
            textColor = RGB(255, 70, 80)
        Case 2
            backColor = RGB(112, 32, 160)
            textColor = RGB(255, 145, 30)
        Case 7
            backColor = RGB(255, 145, 30)
            textColor = RGB(90, 20, 140)
        Case 3
            backColor = RGB(25, 85, 200)
            textColor = RGB(255, 214, 40)
        Case 6
            backColor = RGB(255, 214, 40)
            textColor = RGB(20, 55, 160)
        Case 4
            backColor = RGB(30, 140, 70)
            textColor = RGB(80, 80, 80)
        Case 5
            backColor = RGB(130, 130, 130)
            textColor = RGB(20, 110, 45)
        Case Else
            backColor = RGB(255, 248, 230)
            textColor = RGB(INK_R, INK_G, INK_B)
    End Select
End Sub

Private Sub AddMenuLink(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal startCol As Long, ByVal labelLen As Long, ByVal subAddr As String)
    Dim c As Long
    For c = startCol To startCol + labelLen - 1
        ws.Hyperlinks.Add Anchor:=ws.Cells(rowIndex, c), Address:="", SubAddress:=subAddr
    Next c
End Sub

Private Sub SetupMenu(ByVal ws As Worksheet, ByVal widthChars As Double)
    PrepareCanvas ws, True
    ApplyColumnSizes ws, widthChars
    ws.Rows(1).RowHeight = 16
    SizeTokenRow ws, 2
    ws.Rows(3).RowHeight = 14
    SizeTokenRow ws, 4
    ws.Rows(5).RowHeight = 14
    SizeTokenRow ws, 6
    ws.Rows(7).RowHeight = 14
    SizeTokenRow ws, 8
    ws.Rows(9).RowHeight = 14
    SizeTokenRow ws, 10
    ws.Rows(11).RowHeight = 14
    SizeTokenRow ws, 12
    ws.Rows(13).RowHeight = 14
    PaintPage ws
    PlaceToken ws, 2, MENU_COL, "AMNRO", RGB(47, 62, 70), RGB(255, 255, 255), RGB(47, 62, 70)
    PlaceToken ws, 4, MENU_COL, "BOARD 1", RGB(226, 240, 226), RGB(INK_R, INK_G, INK_B), RGB(46, 107, 62)
    AddMenuLink ws, 4, MENU_COL, 7, "'Board 1'!" & BoardStartAddress()
    PlaceToken ws, 6, MENU_COL, "BOARD 2", RGB(252, 232, 224), RGB(INK_R, INK_G, INK_B), RGB(176, 78, 48)
    AddMenuLink ws, 6, MENU_COL, 7, "'Board 2'!" & BoardStartAddress()
    PlaceToken ws, 8, MENU_COL, "BOARD 3", RGB(226, 236, 248), RGB(INK_R, INK_G, INK_B), RGB(47, 95, 152)
    AddMenuLink ws, 8, MENU_COL, 7, "'Board 3'!" & BoardStartAddress()
    PlaceToken ws, 10, MENU_COL, "BOARD 4", RGB(240, 232, 246), RGB(INK_R, INK_G, INK_B), RGB(122, 82, 150)
    AddMenuLink ws, 10, MENU_COL, 7, "'Board 4'!" & BoardStartAddress()
    PlaceToken ws, 12, MENU_COL, "ALPHABETS", RGB(255, 248, 230), RGB(INK_R, INK_G, INK_B), RGB(36, 52, 71)
    AddMenuLink ws, 12, MENU_COL, 9, "'Alphabets'!A1"
    With ws.Cells(14, MENU_COL)
        .Value = "Each board: " & BoardDescription()
        .Font.Name = "Calibri"
        .Font.Size = 16
        .Font.Color = RGB(INK_R, INK_G, INK_B)
        .HorizontalAlignment = xlLeft
    End With
    ws.Tab.Color = RGB(47, 62, 70)
    HideChrome ws
End Sub

Private Sub SetupProblemSheet(ByVal ws As Worksheet, ByVal titleText As String, ByVal widthChars As Double, ByVal tabColor As Long)
    Dim titleRange As Range

    PrepareCanvas ws, True
    ApplyColumnSizes ws, widthChars
    ApplyBoardRows ws
    PaintPage ws
    Set titleRange = ws.Range(ws.cells(1, FIRST_DIGIT_COL), ws.cells(1, UnitsCol()))
    titleRange.Merge
    With ws.cells(1, FIRST_DIGIT_COL)
        .value = titleText
        .Font.Name = "Calibri"
        .Font.Size = DIGIT_FONT
        .Font.Bold = False
        .Font.Color = RGB(36, 52, 71)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .ShrinkToFit = False
        .WrapText = False
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(PAGE_R, PAGE_G, PAGE_B)
        .Borders.LineStyle = xlNone
    End With
    ClearBoard ws.Name
    ws.Tab.Color = tabColor
    HideChrome ws
End Sub

Private Sub PrepareCanvas(ByVal ws As Worksheet, Optional ByVal skipConfirm As Boolean = False)
    If Not skipConfirm Then
        If Application.WorksheetFunction.CountA(ws.UsedRange) > 0 Then
            If MsgBox("Clear existing cells on " & ws.Name & "?", vbYesNo + vbExclamation, "Clear Canvas") <> vbYes Then
                Exit Sub
            End If
        End If
    End If
    If ws.Range("B1").MergeCells Then
        ws.Range("B1").MergeArea.UnMerge
    End If
    ws.Range(ws.Cells(1, 1), ws.Cells(FIRST_BOARD_ROW + CanvasRows(ws) + 2, CanvasLastCol(ws) + 4)).Clear
End Sub

' The Menu is only a navigation page; keep its compact canvas.
Private Function CanvasRows(ByVal ws As Worksheet) As Long
    If StrComp(ws.Name, "Menu", vbTextCompare) = 0 Then
        CanvasRows = 30
    Else
        CanvasRows = BOARD_ROWS
    End If
End Function

Private Function CanvasLastCol(ByVal ws As Worksheet) As Long
    If StrComp(ws.Name, "Menu", vbTextCompare) = 0 Then
        CanvasLastCol = MENU_COL + 30 - 1
    Else
        CanvasLastCol = BoardMaxCol()
    End If
End Function

Private Sub ApplyColumnSizes(ByVal ws As Worksheet, ByVal widthChars As Double)
    Dim lastCol As Long

    lastCol = CanvasLastCol(ws)
    ws.Columns(1).ColumnWidth = 3
    ws.Range(ws.Columns(FIRST_DIGIT_COL), ws.Columns(lastCol)).ColumnWidth = widthChars
    ws.Range(ws.Columns(lastCol + 1), ws.Columns(lastCol + 4)).ColumnWidth = 3
End Sub

Private Sub ApplyBoardRows(ByVal ws As Worksheet)
    ws.Rows(1).RowHeight = 72
    ws.Rows(2).RowHeight = 12
    ws.Range(ws.Rows(FIRST_BOARD_ROW), ws.Rows(BoardMaxRow())).RowHeight = CDbl(SQUARE_PX) * 72# / 96#
    ws.Rows(BoardMaxRow() + 1).RowHeight = 12
End Sub

Private Sub SizeTokenRow(ByVal ws As Worksheet, ByVal rowIndex As Long)
    ws.rows(rowIndex).rowHeight = CDbl(SQUARE_PX) * 72# / 96#
End Sub

Private Sub PaintPage(ByVal ws As Worksheet)
    PaintPageBlock ws.Range(ws.Cells(1, 1), ws.Cells(FIRST_BOARD_ROW + CanvasRows(ws) + 2, CanvasLastCol(ws) + 4))
End Sub

Private Sub PaintEmptyGrid(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    StyleEmptySquare ws.Range(ws.Cells(FIRST_BOARD_ROW, FIRST_DIGIT_COL), ws.Cells(BoardMaxRow(), BoardMaxCol()))
End Sub

Private Sub ResetDigitRow(ByVal ws As Worksheet, ByVal sheetRow As Long)
    StyleEmptySquare ws.Range(ws.Cells(sheetRow, FIRST_DIGIT_COL), ws.Cells(sheetRow, BoardMaxCol()))
End Sub

Private Sub StyleEmptySquare(ByVal cell As Range)
    With cell
        .value = ""
        .Font.Name = "Calibri"
        .Font.Size = DIGIT_FONT
        .Font.Bold = False
        .Font.Color = RGB(INK_R, INK_G, INK_B)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .ShrinkToFit = False
        .WrapText = False
        .numberFormat = "@"
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(196, 188, 176)
    End With
End Sub

Private Sub PlaceToken(ByVal ws As Worksheet, ByVal SheetRow As Long, ByVal startCol As Long, ByVal textValue As String, ByVal fillColor As Long, ByVal fontColor As Long, ByVal edgeColor As Long)
    Dim index As Long
    Dim cell As Range
    Dim block As Range

    If startCol < 1 Then
        Exit Sub
    End If
    For index = 1 To Len(textValue)
        Set cell = ws.cells(SheetRow, startCol + index - 1)
        With cell
            .numberFormat = "@"
            .value = mid$(textValue, index, 1)
            .Font.Name = "Calibri"
            .Font.Size = DIGIT_FONT
            .Font.Bold = False
            .Font.Color = fontColor
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .ShrinkToFit = False
            .WrapText = False
            .Interior.Pattern = xlSolid
            .Interior.Color = fillColor
        End With
    Next index
    Set block = ws.Range(ws.cells(SheetRow, startCol), ws.cells(SheetRow, startCol + Len(textValue) - 1))
    block.Borders.LineStyle = xlNone
    OutlineBlock block, edgeColor
    RegisterWrittenNumber ws, SheetRow, startCol, textValue
End Sub

Private Sub OutlineBlock(ByVal block As Range, ByVal edgeColor As Long)
    Dim edge As Variant
    Dim index As Long

    edge = Array(xlEdgeLeft, xlEdgeTop, xlEdgeRight, xlEdgeBottom)
    For index = LBound(edge) To UBound(edge)
        With block.Borders(edge(index))
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = edgeColor
        End With
    Next index
End Sub

Private Sub DrawAnswerLine(ByVal ws As Worksheet, ByVal SheetRow As Long, ByVal digitWidth As Long)
    Dim col As Long
    Dim leftCol As Long

    leftCol = UnitsCol() - digitWidth + 1
    For col = leftCol To UnitsCol()
        With ws.cells(SheetRow, col).Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(36, 52, 71)
        End With
    Next col
End Sub

Private Sub HideChrome(ByVal ws As Worksheet)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 100
End Sub

Private Function EnsureSheet(ByVal book As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    Set ws = FindSheet(book, sheetName)
    If Not ws Is Nothing Then
        Set EnsureSheet = ws
        Exit Function
    End If
    If sheetName = "Menu" Then
        If book.Worksheets.count = 1 Then
            If Len(CStr(book.Worksheets(1).cells(1, 1).value)) = 0 Then
                book.Worksheets(1).Name = "Menu"
                Set EnsureSheet = book.Worksheets(1)
                Exit Function
            End If
        End If
    End If
    Set ws = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.count))
    ws.Name = sheetName
    Set EnsureSheet = ws
End Function

Private Function FindSheet(ByVal book As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    For Each ws In book.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            Set FindSheet = ws
            Exit Function
        End If
    Next ws
    Set FindSheet = Nothing
End Function

Private Function UnitsCol() As Long
    UnitsCol = BoardMaxCol()
End Function

Public Function BoardStartAddress() As String
    BoardStartAddress = ThisWorkbook.Worksheets(1).Cells(FIRST_BOARD_ROW, FIRST_DIGIT_COL).Address(False, False)
End Function

Private Function SheetRow(ByVal gridRow As Long) As Long
    SheetRow = FIRST_BOARD_ROW + gridRow - 1
End Function

Private Function WidthCharsForPoints(ByVal ws As Worksheet, ByVal targetPts As Double) As Double
    Dim scratch As Range
    Dim lo As Double
    Dim hi As Double
    Dim mid As Double
    Dim index As Long

    Set scratch = ws.Columns(40)
    lo = 1#
    hi = 40#
    For index = 1 To 28
        mid = (lo + hi) / 2#
        scratch.ColumnWidth = mid
        If scratch.width < targetPts Then
            lo = mid
        Else
            hi = mid
        End If
    Next index
    scratch.ColumnWidth = hi
    WidthCharsForPoints = scratch.ColumnWidth
    scratch.ColumnWidth = 8.43
End Function

' =============================================================================
' Join digits / Split digits
' A joined group is 2+ adjacent single-digit cells in one board row. Each digit
' stays in its own cell (no merged cells). The cells lean toward each other
' (left cells right-aligned, right cells left-aligned) and the borders between
' them are removed, so 1 and 4 read as 14 across the same cells.
' Groups are stored on the very hidden sheet _JoinGroups (Sheet, Row, StartCol,
' EndCol), so they survive save/reopen. Adjacent digits are already read as one
' number by the tokenizer; the group marks that number as joined in Facts.
' =============================================================================

Public Sub JoinSelectedDigits()
    Dim ws As Worksheet
    Dim sel As Range
    Dim r As Long
    Dim c1 As Long
    Dim c2 As Long
    Dim c As Long
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim keepS() As String
    Dim keepR() As Long
    Dim keepA() As Long
    Dim keepB() As Long
    Dim keepCount As Long
    Dim i As Long
    Dim changed As Boolean
    Dim eventsWere As Boolean
    Dim problem As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set sel = Selection

    If Not IsBoardSheet(ws) Then
        problem = "Join digits works on Board 1 to Board 4."
    ElseIf sel.Areas.Count > 1 Then
        problem = "Select one block of adjacent cells in a single row."
    ElseIf sel.Rows.Count <> 1 Or sel.Columns.Count < 2 Then
        problem = "Select 2 or more adjacent cells in one row."
    ElseIf Not BoardContains(sel.Row, sel.Column, sel.Row + sel.Rows.Count - 1, sel.Column + sel.Columns.Count - 1) Then
        problem = "The selection must be inside the board (" & BoardAddress() & ")."
    Else
        For c = sel.Column To sel.Column + sel.Columns.Count - 1
            If Not IsSingleDigitCell(ws.Cells(sel.Row, c)) Then
                problem = "Every selected cell must hold a single digit (0-9)."
                Exit For
            End If
        Next c
    End If
    If Len(problem) > 0 Then
        MsgBox problem, vbExclamation, "Join digits"
        Exit Sub
    End If

    RestoreTint
    r = sel.Row
    c1 = sel.Column
    c2 = sel.Column + sel.Columns.Count - 1

    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    ReDim keepS(1 To gCount + 1)
    ReDim keepR(1 To gCount + 1)
    ReDim keepA(1 To gCount + 1)
    ReDim keepB(1 To gCount + 1)
    ' Absorb existing groups on this row that touch or overlap the selection.
    Do
        changed = False
        For i = 1 To gCount
            If Len(gSheets(i)) > 0 Then
                If StrComp(gSheets(i), ws.Name, vbTextCompare) = 0 And gRows(i) = r Then
                    If gStart(i) <= c2 + 1 And gEnd(i) >= c1 - 1 Then
                        If gStart(i) < c1 Then c1 = gStart(i)
                        If gEnd(i) > c2 Then c2 = gEnd(i)
                        gSheets(i) = ""
                        changed = True
                    End If
                End If
            End If
        Next i
    Loop While changed
    For i = 1 To gCount
        If Len(gSheets(i)) > 0 Then
            keepCount = keepCount + 1
            keepS(keepCount) = gSheets(i)
            keepR(keepCount) = gRows(i)
            keepA(keepCount) = gStart(i)
            keepB(keepCount) = gEnd(i)
        End If
    Next i
    keepCount = keepCount + 1
    keepS(keepCount) = ws.Name
    keepR(keepCount) = r
    keepA(keepCount) = c1
    keepB(keepCount) = c2

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    SaveJoinGroups keepS, keepR, keepA, keepB, keepCount
    ApplyJoinVisual ws, r, c1, c2
    ws.Activate
    sel.Select
    Application.EnableEvents = eventsWere
    ShowSelectionRoot ws, sel
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Public Sub SplitSelectedDigits()
    Dim ws As Worksheet
    Dim sel As Range
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim keepS() As String
    Dim keepR() As Long
    Dim keepA() As Long
    Dim keepB() As Long
    Dim keepCount As Long
    Dim i As Long
    Dim hit As Boolean
    Dim removed As Long
    Dim eventsWere As Boolean
    Dim selR1 As Long
    Dim selR2 As Long
    Dim selC1 As Long
    Dim selC2 As Long

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set sel = Selection
    If Not IsBoardSheet(ws) Then
        MsgBox "Split digits works on Board 1 to Board 4.", vbExclamation, "Split digits"
        Exit Sub
    End If

    RestoreTint
    selR1 = sel.Row
    selR2 = sel.Row + sel.Rows.Count - 1
    selC1 = sel.Column
    selC2 = sel.Column + sel.Columns.Count - 1

    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    ReDim keepS(1 To gCount + 1)
    ReDim keepR(1 To gCount + 1)
    ReDim keepA(1 To gCount + 1)
    ReDim keepB(1 To gCount + 1)

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For i = 1 To gCount
        hit = False
        If StrComp(gSheets(i), ws.Name, vbTextCompare) = 0 Then
            If gRows(i) >= selR1 And gRows(i) <= selR2 Then
                If gStart(i) <= selC2 And gEnd(i) >= selC1 Then hit = True
            End If
        End If
        If hit Then
            RestoreJoinVisual ws, gRows(i), gStart(i), gEnd(i)
            removed = removed + 1
        Else
            keepCount = keepCount + 1
            keepS(keepCount) = gSheets(i)
            keepR(keepCount) = gRows(i)
            keepA(keepCount) = gStart(i)
            keepB(keepCount) = gEnd(i)
        End If
    Next i
    If removed > 0 Then SaveJoinGroups keepS, keepR, keepA, keepB, keepCount
    Application.EnableEvents = eventsWere
    If removed = 0 Then
        SetStatusText "Split digits: no joined group in the selection"
    End If
    ShowSelectionRoot ws, Selection
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

Private Function IsSingleDigitCell(ByVal cell As Range) As Boolean
    Dim t As String

    If cell.MergeCells Then Exit Function
    t = Trim$(CellDigits(cell))
    If Len(t) <> 1 Then Exit Function
    IsSingleDigitCell = (t >= "0" And t <= "9")
End Function

Private Function JoinSheet(ByVal createIfMissing As Boolean) As Worksheet
    Dim ws As Worksheet
    Dim previousSheet As Object
    Dim previousBook As Workbook
    Dim previousSelection As Range
    Dim eventsWere As Boolean
    Dim screenWere As Boolean
    Dim errNumber As Long
    Dim errText As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(JOIN_SHEET)
    On Error GoTo 0
    If ws Is Nothing And createIfMissing Then
        ' Adding a sheet activates it. Remember where the user was and return there
        ' after hiding the storage sheet, otherwise Excel moves to a neighbouring sheet.
        Set previousBook = ActiveWorkbook
        Set previousSheet = ActiveSheet
        If TypeName(Selection) = "Range" Then Set previousSelection = Selection
        eventsWere = Application.EnableEvents
        screenWere = Application.ScreenUpdating
        On Error GoTo Failed
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = JOIN_SHEET
        ws.Range("A1").Value = "Sheet"
        ws.Range("B1").Value = "Row"
        ws.Range("C1").Value = "StartCol"
        ws.Range("D1").Value = "EndCol"
        ws.Visible = xlSheetVeryHidden
        GoTo Finish
Failed:
        errNumber = Err.Number
        errText = Err.Description
Finish:
        On Error Resume Next
        If Not previousSheet Is Nothing Then previousSheet.Activate
        If Not previousSelection Is Nothing Then
            If ActiveSheet Is previousSelection.Worksheet Then previousSelection.Select
        End If
        If Not previousBook Is Nothing Then
            If Not ActiveWorkbook Is previousBook Then previousBook.Activate
        End If
        Application.EnableEvents = eventsWere
        Application.ScreenUpdating = screenWere
        On Error GoTo 0
        If errNumber <> 0 Then Err.Raise errNumber, "DigitBoard.JoinSheet", errText
    End If
    Set JoinSheet = ws
End Function

Private Sub LoadJoinGroups(ByRef gSheets() As String, ByRef gRows() As Long, ByRef gStart() As Long, ByRef gEnd() As Long, ByRef gCount As Long)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim n As Long
    Dim data As Variant

    gCount = 0
    ReDim gSheets(1 To 1)
    ReDim gRows(1 To 1)
    ReDim gStart(1 To 1)
    ReDim gEnd(1 To 1)
    Set ws = JoinSheet(False)
    If ws Is Nothing Then Exit Sub
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    ReDim gSheets(1 To lastRow)
    ReDim gRows(1 To lastRow)
    ReDim gStart(1 To lastRow)
    ReDim gEnd(1 To lastRow)
    data = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 4)).Value
    For r = 1 To lastRow - 1
        If Len(Trim$(CStr(data(r, 1)))) > 0 And IsNumeric(data(r, 2)) _
            And IsNumeric(data(r, 3)) And IsNumeric(data(r, 4)) Then
            n = n + 1
            gSheets(n) = Trim$(CStr(data(r, 1)))
            gRows(n) = CLng(data(r, 2))
            gStart(n) = CLng(data(r, 3))
            gEnd(n) = CLng(data(r, 4))
        End If
    Next r
    gCount = n
End Sub

Private Sub SaveJoinGroups(ByRef gSheets() As String, ByRef gRows() As Long, ByRef gStart() As Long, ByRef gEnd() As Long, ByVal gCount As Long)
    Dim ws As Worksheet
    Dim i As Long

    Set ws = JoinSheet(gCount > 0)
    If ws Is Nothing Then Exit Sub
    ws.Cells.ClearContents
    ws.Range("A1").Value = "Sheet"
    ws.Range("B1").Value = "Row"
    ws.Range("C1").Value = "StartCol"
    ws.Range("D1").Value = "EndCol"
    For i = 1 To gCount
        ws.Cells(i + 1, 1).Value = gSheets(i)
        ws.Cells(i + 1, 2).Value = gRows(i)
        ws.Cells(i + 1, 3).Value = gStart(i)
        ws.Cells(i + 1, 4).Value = gEnd(i)
    Next i
    If ws.Visible <> xlSheetVeryHidden Then ws.Visible = xlSheetVeryHidden
End Sub

Private Function JoinGroupIdAt(ByRef gSheets() As String, ByRef gRows() As Long, ByRef gStart() As Long, ByRef gEnd() As Long, ByVal gCount As Long, ByVal sheetName As String, ByVal r As Long, ByVal c As Long) As Long
    Dim i As Long

    For i = 1 To gCount
        If gRows(i) = r And c >= gStart(i) And c <= gEnd(i) Then
            If StrComp(gSheets(i), sheetName, vbTextCompare) = 0 Then
                JoinGroupIdAt = i
                Exit Function
            End If
        End If
    Next i
End Function

Private Sub ApplyJoinVisual(ByVal ws As Worksheet, ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long)
    Dim n As Long
    Dim i As Long
    Dim cell As Range
    Dim block As Range

    n = c2 - c1 + 1
    For i = 1 To n
        Set cell = ws.Cells(r, c1 + i - 1)
        cell.IndentLevel = 0
        Select Case AmnroModel.JoinAlignFor(i, n)
            Case "right"
                cell.HorizontalAlignment = xlRight
            Case "left"
                cell.HorizontalAlignment = xlLeft
            Case Else
                cell.HorizontalAlignment = xlCenter
        End Select
        cell.VerticalAlignment = xlCenter
    Next i
    Set block = ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))
    If n > 1 Then block.Borders(xlInsideVertical).LineStyle = xlNone
    OutlineBlock block, RGB(36, 52, 71)
End Sub

Private Sub RestoreJoinVisual(ByVal ws As Worksheet, ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long)
    Dim c As Long
    Dim cell As Range
    Dim edge As Variant
    Dim k As Long

    edge = Array(xlEdgeLeft, xlEdgeTop, xlEdgeRight, xlEdgeBottom)
    For c = c1 To c2
        Set cell = ws.Cells(r, c)
        cell.HorizontalAlignment = xlCenter
        cell.IndentLevel = 0
        For k = LBound(edge) To UBound(edge)
            With cell.Borders(edge(k))
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(196, 188, 176)
            End With
        Next k
    Next c
End Sub

' Drop groups whose cells are no longer all single digits (cleared, overwritten,
' rotated away) or whose sheet is gone, and restore the look of the remaining cells.
Public Sub PruneJoinGroups()
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim keepS() As String
    Dim keepR() As Long
    Dim keepA() As Long
    Dim keepB() As Long
    Dim keepCount As Long
    Dim i As Long
    Dim c As Long
    Dim ws As Worksheet
    Dim valid As Boolean
    Dim dropped As Boolean
    Dim eventsWere As Boolean
    Static busy As Boolean

    If busy Then Exit Sub
    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    If gCount < 1 Then Exit Sub
    ReDim keepS(1 To gCount)
    ReDim keepR(1 To gCount)
    ReDim keepA(1 To gCount)
    ReDim keepB(1 To gCount)
    For i = 1 To gCount
        valid = False
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(gSheets(i))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If IsBoardSheet(ws) And gEnd(i) > gStart(i) Then
                If BoardContains(gRows(i), gStart(i), gRows(i), gEnd(i)) Then
                valid = True
                For c = gStart(i) To gEnd(i)
                    If Not IsSingleDigitCell(ws.Cells(gRows(i), c)) Then
                        valid = False
                        Exit For
                    End If
                Next c
                End If
            End If
        End If
        If valid Then
            keepCount = keepCount + 1
            keepS(keepCount) = gSheets(i)
            keepR(keepCount) = gRows(i)
            keepA(keepCount) = gStart(i)
            keepB(keepCount) = gEnd(i)
        Else
            dropped = True
        End If
    Next i
    If Not dropped Then Exit Sub

    busy = True
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    For i = 1 To gCount
        If Not GroupKept(gSheets(i), gRows(i), gStart(i), gEnd(i), keepS, keepR, keepA, keepB, keepCount) Then
            Set ws = Nothing
            On Error Resume Next
            Set ws = ThisWorkbook.Worksheets(gSheets(i))
            On Error GoTo Cleanup
            If Not ws Is Nothing Then
                If IsBoardSheet(ws) Then
                    If gStart(i) >= 1 And gEnd(i) <= ws.Columns.Count And gRows(i) >= 1 And gEnd(i) >= gStart(i) Then
                        RestoreJoinVisual ws, gRows(i), gStart(i), gEnd(i)
                    End If
                End If
            End If
        End If
    Next i
    SaveJoinGroups keepS, keepR, keepA, keepB, keepCount
Cleanup:
    Application.EnableEvents = eventsWere
    busy = False
End Sub

Private Function GroupKept(ByVal s As String, ByVal r As Long, ByVal a As Long, ByVal b As Long, ByRef keepS() As String, ByRef keepR() As Long, ByRef keepA() As Long, ByRef keepB() As Long, ByVal keepCount As Long) As Boolean
    Dim i As Long

    For i = 1 To keepCount
        If keepR(i) = r And keepA(i) = a And keepB(i) = b Then
            If StrComp(keepS(i), s, vbTextCompare) = 0 Then
                GroupKept = True
                Exit Function
            End If
        End If
    Next i
End Function

' Cells used by Reverse and Opposite: touched joined groups are included whole,
' without adding the preceding sign (the sign stays in front of the number).
' Selections that touch no joined group keep their original cells and order.
Private Sub ActionCells(ByVal target As Range, ByRef outCells() As Range, ByRef outCount As Long)
    Dim cells() As Range
    Dim cellCount As Long
    Dim i As Long
    Dim j As Long
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim localRows() As Long
    Dim localStart() As Long
    Dim localEnd() As Long
    Dim localSigns() As Boolean
    Dim localCount As Long
    Dim rows() As Long
    Dim cols() As Long
    Dim exRows() As Long
    Dim exCols() As Long
    Dim exCount As Long
    Dim expanded As Boolean
    Dim actionTarget As Range

    outCount = 0
    ReDim outCells(1 To 1)
    If target Is Nothing Then Exit Sub
    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    If gCount > 0 Then
        LocalJoinGroups target, gSheets, gRows, gStart, gEnd, gCount, False, localRows, localStart, localEnd, localSigns, localCount
    End If

    ' Preserve the original action behaviour when the selection touches no group.
    expanded = JoinedActionApplies(target)
    If Not expanded Then
        Dim cell As Range
        Set actionTarget = PopulatedCells(target)
        If actionTarget Is Nothing Then Exit Sub
        ReDim outCells(1 To CLng(actionTarget.Cells.CountLarge))
        For Each cell In actionTarget.Cells
            outCount = outCount + 1
            Set outCells(outCount) = cell
        Next cell
        Exit Sub
    End If

    OrderedCells target, cells, cellCount
    If cellCount < 1 Then Exit Sub
    ReDim rows(1 To cellCount)
    ReDim cols(1 To cellCount)
    For i = 1 To cellCount
        rows(i) = cells(i).Row
        cols(i) = cells(i).Column
    Next i
    AmnroModel.ExpandJoinedCoordinates rows, cols, cellCount, localRows, localStart, localEnd, localSigns, localCount, exRows, exCols, exCount
    If exCount < 1 Then Exit Sub
    ReDim outCells(1 To exCount)
    For j = 1 To exCount
        Set outCells(j) = target.Worksheet.Cells(exRows(j), exCols(j))
    Next j
    outCount = exCount
End Sub

Private Function JoinedActionApplies(ByVal target As Range) As Boolean
    JoinedActionApplies = (Len(JoinVisualState(target)) > 0)
End Function

' Record the joined groups touched by a target before a transforming action,
' because the existing writers centre each cell they change.
Private Function JoinVisualState(ByVal target As Range) As String
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim lr() As Long
    Dim la() As Long
    Dim lb() As Long
    Dim ls() As Boolean
    Dim n As Long
    Dim g As Long
    Dim result As String
    Dim ws As Worksheet

    If target Is Nothing Then Exit Function
    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    If gCount < 1 Then Exit Function
    LocalJoinGroups target, gSheets, gRows, gStart, gEnd, gCount, False, lr, la, lb, ls, n
    Set ws = target.Worksheet
    For g = 1 To n
        If Not Intersect(target, ws.Range(ws.Cells(lr(g), la(g)), ws.Cells(lr(g), lb(g)))) Is Nothing Then
            result = result & CStr(lr(g)) & ":" & CStr(la(g)) & ":" & CStr(lb(g)) & ";"
        End If
    Next g
    JoinVisualState = result
End Function

Private Sub RestoreJoinVisualState(ByVal ws As Worksheet, ByVal state As String)
    Dim groups() As String
    Dim parts() As String
    Dim i As Long
    Dim r As Long
    Dim c1 As Long
    Dim c2 As Long

    If Len(state) = 0 Then Exit Sub
    groups = Split(state, ";")
    For i = LBound(groups) To UBound(groups)
        If Len(groups(i)) > 0 Then
            parts = Split(groups(i), ":")
            r = CLng(parts(0))
            c1 = CLng(parts(1))
            c2 = CLng(parts(2))
            If JoinGroupIsValid(ws, r, c1, c2) Then ApplyJoinVisual ws, r, c1, c2
        End If
    Next i
End Sub

' =============================================================================
' Automatically join multi-digit numbers written to a board
' =============================================================================
Private Sub BeginJoinBatch()
    Set mJoinBatch = New Collection
    mJoinBatchOn = True
End Sub

Private Sub EndJoinBatch(ByVal ws As Worksheet)
    Dim pending As Collection

    If Not mJoinBatchOn Then Exit Sub
    Set pending = mJoinBatch
    mJoinBatchOn = False
    Set mJoinBatch = Nothing
    If Not ws Is Nothing Then
        If Not pending Is Nothing Then
            If pending.Count > 0 Then ApplyWrittenJoins ws, pending
        End If
    End If
End Sub

Private Sub RegisterWrittenNumber(ByVal ws As Worksheet, ByVal r As Long, ByVal startCol As Long, ByVal textValue As String)
    Dim pending As Collection

    If Not IsBoardSheet(ws) Then Exit Sub
    If Not ws.Parent Is ThisWorkbook Then Exit Sub
    If mJoinBatchOn Then
        mJoinBatch.Add CStr(r) & "|" & CStr(startCol) & "|" & textValue
        Exit Sub
    End If
    Set pending = New Collection
    pending.Add CStr(r) & "|" & CStr(startCol) & "|" & textValue
    ApplyWrittenJoins ws, pending
End Sub

Private Sub QueueVerticalOverwrite(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal textValue As String)
    Dim i As Long

    For i = 1 To Len(textValue)
        RegisterWrittenNumber ws, r + i - 1, c, ""
    Next i
End Sub

' Replace groups overlapping newly written cells. Every multi-digit run of a written
' number becomes its own joined group; leading signs and decimal points stay separate.
Private Sub ApplyWrittenJoins(ByVal ws As Worksheet, ByVal pending As Collection)
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim c As Long
    Dim entry As String
    Dim firstBar As Long
    Dim secondBar As Long
    Dim wRows() As Long
    Dim wStart() As Long
    Dim writtenEnd() As Long
    Dim wText() As String
    Dim gSheets() As String
    Dim gRows() As Long
    Dim gStart() As Long
    Dim gEnd() As Long
    Dim gCount As Long
    Dim outS() As String
    Dim outR() As Long
    Dim outA() As Long
    Dim outB() As Long
    Dim outCount As Long
    Dim cap As Long
    Dim overlap As Boolean
    Dim covered As Boolean
    Dim removedAny As Boolean
    Dim added As Long
    Dim runStart As Long
    Dim ch As String
    Dim eventsWere As Boolean

    n = pending.Count
    If n < 1 Then Exit Sub
    ReDim wRows(1 To n)
    ReDim wStart(1 To n)
    ReDim writtenEnd(1 To n)
    ReDim wText(1 To n)
    cap = 0
    For i = 1 To n
        entry = CStr(pending.Item(i))
        firstBar = InStr(entry, "|")
        secondBar = InStr(firstBar + 1, entry, "|")
        wRows(i) = CLng(Left$(entry, firstBar - 1))
        wStart(i) = CLng(Mid$(entry, firstBar + 1, secondBar - firstBar - 1))
        wText(i) = Mid$(entry, secondBar + 1)
        writtenEnd(i) = wStart(i) + Len(wText(i)) - 1
        If writtenEnd(i) < wStart(i) Then writtenEnd(i) = wStart(i)
        cap = cap + Len(wText(i)) + 1
    Next i

    LoadJoinGroups gSheets, gRows, gStart, gEnd, gCount
    cap = cap + gCount + 1
    ReDim outS(1 To cap)
    ReDim outR(1 To cap)
    ReDim outA(1 To cap)
    ReDim outB(1 To cap)

    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False

    For i = 1 To gCount
        overlap = False
        If StrComp(gSheets(i), ws.Name, vbTextCompare) = 0 Then
            For j = 1 To n
                If wRows(j) = gRows(i) And wStart(j) <= gEnd(i) And writtenEnd(j) >= gStart(i) Then
                    overlap = True
                    Exit For
                End If
            Next j
        End If
        If overlap Then
            removedAny = True
            For c = gStart(i) To gEnd(i)
                covered = False
                For j = 1 To n
                    If wRows(j) = gRows(i) And c >= wStart(j) And c <= writtenEnd(j) Then
                        covered = True
                        Exit For
                    End If
                Next j
                ' Redraw only the edges that separate removed leftovers from new output.
                If Not covered Then RestoreJoinVisual ws, gRows(i), c, c
            Next c
            ' Restore boundaries directly beside the remaining leftover cells.
            For c = gStart(i) To gEnd(i)
                covered = False
                For j = 1 To n
                    If wRows(j) = gRows(i) And c >= wStart(j) And c <= writtenEnd(j) Then covered = True
                Next j
                If covered Then RestoreJoinVisual ws, gRows(i), c, c
            Next c
        Else
            outCount = outCount + 1
            outS(outCount) = gSheets(i)
            outR(outCount) = gRows(i)
            outA(outCount) = gStart(i)
            outB(outCount) = gEnd(i)
        End If
    Next i

    k = outCount
    For i = 1 To n
        If AmnroModel.IsSignedNumberString(wText(i)) Then
            If wRows(i) >= FIRST_BOARD_ROW And wRows(i) <= BoardMaxRow() Then
                runStart = 0
                For c = 1 To Len(wText(i)) + 1
                    ch = ""
                    If c <= Len(wText(i)) Then ch = Mid$(wText(i), c, 1)
                    If IsDigitChar(ch) Then
                        If runStart = 0 Then runStart = wStart(i) + c - 1
                    Else
                        If runStart > 0 Then
                            If wStart(i) + c - 2 > runStart Then
                                If runStart >= FIRST_DIGIT_COL And wStart(i) + c - 2 <= BoardMaxCol() Then
                                    outCount = outCount + 1
                                    outS(outCount) = ws.Name
                                    outR(outCount) = wRows(i)
                                    outA(outCount) = runStart
                                    outB(outCount) = wStart(i) + c - 2
                                    added = added + 1
                                End If
                            End If
                            runStart = 0
                        End If
                    End If
                Next c
            End If
        End If
    Next i

    If removedAny Or added > 0 Then
        SaveJoinGroups outS, outR, outA, outB, outCount
        For i = k + 1 To outCount
            ApplyJoinVisual ws, outR(i), outA(i), outB(i)
        Next i
    End If
Cleanup:
    Application.EnableEvents = eventsWere
End Sub

' After rotating a vertical column into a row, join the resulting horizontal numbers.
Private Sub JoinHorizontalRuns(ByVal ws As Worksheet, ByVal block As Range)
    Dim textValue As String
    Dim c As Long
    Dim ch As String

    textValue = ""
    For c = 1 To block.Columns.Count
        If IsLiveFormula(block.Cells(1, c)) Then
            ch = "#"
        Else
            ch = Trim$(CellDigits(block.Cells(1, c)))
            If Len(ch) <> 1 Then
                If Len(ch) > 0 Then ch = "#"
            End If
        End If
        textValue = textValue & IIf(Len(ch) = 0, "#", ch)
    Next c
    ' Split into contiguous numeric segments without rewriting any cell values.
    Dim pending As Collection
    Dim segment As String
    Dim segStart As Long
    Set pending = New Collection
    segStart = 1
    For c = 1 To Len(textValue) + 1
        ch = "#"
        If c <= Len(textValue) Then ch = Mid$(textValue, c, 1)
        If IsDigitChar(ch) Or ch = "." Or ((ch = "+" Or ch = "-") And Len(segment) = 0) Then
            If Len(segment) = 0 Then segStart = c
            segment = segment & ch
        Else
            If Len(segment) > 0 Then
                pending.Add CStr(block.Row) & "|" & CStr(block.Column + segStart - 1) & "|" & segment
                segment = ""
            End If
        End If
    Next c
    If pending.Count > 0 Then ApplyWrittenJoins ws, pending
End Sub

Public Sub WriteSelectedSum()
    WriteSelectedArithmetic False
End Sub

Public Sub WriteSelectedProduct()
    WriteSelectedArithmetic True
End Sub

' Write the sum or product of the selected whole numbers into the first free
' position below the selection. Multi-digit results are registered as joined groups.
Private Sub WriteSelectedArithmetic(ByVal useProduct As Boolean)
    Dim ws As Worksheet
    Dim sel As Range
    Dim tokens() As String
    Dim flags() As Boolean
    Dim count As Long
    Dim resultText As String
    Dim area As Range
    Dim bottomRow As Long
    Dim leftCol As Long
    Dim r As Long
    Dim c As Long
    Dim destRow As Long
    Dim destCol As Long
    Dim eventsWere As Boolean
    Dim screenWere As Boolean
    Dim labelText As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set sel = Selection
    If useProduct Then labelText = "Write product" Else labelText = "Write sum"
    If Not IsBoardSheet(ws) Then
        MsgBox labelText & " works on Board 1 to Board 4.", vbExclamation, labelText
        Exit Sub
    End If
    Set sel = Intersect(sel, BoardRange(ws))
    If sel Is Nothing Then Exit Sub
    RestoreTint
    PruneJoinGroups
    Set sel = ExpandJoinedRange(sel, True)
    CollectTokensJoined sel, tokens, flags, count
    If count < 1 Then
        MsgBox "Select one or more numbers first.", vbExclamation, labelText
        Exit Sub
    End If
    If useProduct Then
        If count < 2 Then
            MsgBox "Select at least two numbers to multiply.", vbExclamation, labelText
            Exit Sub
        End If
        resultText = AmnroModel.WholeProduct(tokens, count)
    Else
        resultText = AmnroModel.WholeSum(tokens, count)
    End If

    For Each area In sel.Areas
        If area.Row + area.Rows.Count - 1 > bottomRow Then bottomRow = area.Row + area.Rows.Count - 1
        If leftCol = 0 Or area.Column < leftCol Then leftCol = area.Column
    Next area
    If leftCol < FIRST_DIGIT_COL Then leftCol = FIRST_DIGIT_COL

    For r = bottomRow + 1 To BoardMaxRow()
        If Not RowHasFreeResultSpace(ws, r, Len(resultText)) Then GoTo NextResultRow
        If FreeResultPosition(ws, r, leftCol, Len(resultText)) Then
            destRow = r
            destCol = leftCol
            Exit For
        End If
        For c = FIRST_DIGIT_COL To BoardMaxCol() - Len(resultText) + 1
            If FreeResultPosition(ws, r, c, Len(resultText)) Then
                destRow = r
                destCol = c
                Exit For
            End If
        Next c
        If destRow > 0 Then Exit For
NextResultRow:
    Next r
    If destRow = 0 Then
        MsgBox "There is no free space below the selection for " & resultText & ".", vbExclamation, labelText
        Exit Sub
    End If

    If Not BoardContains(destRow, destCol, destRow, destCol + Len(resultText) - 1) Then Exit Sub
    eventsWere = Application.EnableEvents
    screenWere = Application.ScreenUpdating
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    PlaceAcross ws, destRow, destCol, resultText, ws.Columns(FIRST_DIGIT_COL).ColumnWidth, CDbl(SQUARE_PX) * 72# / 96#
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
    ws.Range(ws.Cells(destRow, destCol), ws.Cells(destRow, destCol + Len(resultText) - 1)).Select
    ShowSelectionRoot ws, Selection
    ReturnFocusToSheet
    Exit Sub
Cleanup:
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWere
End Sub

Private Function RowHasFreeResultSpace(ByVal ws As Worksheet, ByVal r As Long, ByVal width As Long) As Boolean
    Dim vals As Variant
    Dim formulas As Variant
    Dim occupied() As Boolean
    Dim c As Long
    Dim i As Long
    Dim free As Boolean

    If width < 1 Or width > DIGIT_COLS Then Exit Function
    vals = ws.Range(ws.Cells(r, FIRST_DIGIT_COL - 1), ws.Cells(r, BoardMaxCol() + 1)).Value2
    formulas = ws.Range(ws.Cells(r, FIRST_DIGIT_COL - 1), ws.Cells(r, BoardMaxCol() + 1)).Formula
    ReDim occupied(0 To DIGIT_COLS + 1)
    For c = 1 To DIGIT_COLS + 2
        occupied(c - 1) = HasScanValue(vals(1, c))
        If Not occupied(c - 1) Then
            If Not IsError(formulas(1, c)) Then
                occupied(c - 1) = (Len(Trim$(CStr(formulas(1, c)))) > 0)
            End If
        End If
    Next c
    occupied(0) = False
    occupied(DIGIT_COLS + 1) = False
    For c = 1 To DIGIT_COLS - width + 1
        free = True
        For i = c - 1 To c + width
            If occupied(i) Then
                free = False
                Exit For
            End If
        Next i
        If free Then
            RowHasFreeResultSpace = True
            Exit Function
        End If
    Next c
End Function

Public Function FreeResultPosition(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal width As Long) As Boolean
    Dim i As Long
    Dim cell As Range

    If width < 1 Or c < FIRST_DIGIT_COL Or c + width - 1 > BoardMaxCol() Then Exit Function
    ' Only board digits can run into the result; the margin beside the board
    ' does not block its first or last column.
    For i = c - 1 To c + width
        If i >= FIRST_DIGIT_COL And i <= BoardMaxCol() Then
            Set cell = ws.Cells(r, i)
            If cell.MergeCells Then Exit Function
            If Len(Trim$(cell.Formula)) > 0 Or Len(Trim$(CellDigits(cell))) > 0 Then Exit Function
        End If
    Next i
    FreeResultPosition = True
End Function
