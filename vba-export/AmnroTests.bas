Attribute VB_Name = "AmnroTests"
Option Explicit

' =============================================================================
' AmnroTests: @xlide-test unit tests for AmnroModel and DigitBoard pure logic.
' Run via XLIDE Unit Tests on Windows Excel, or call RunAllAmnroTests.
' =============================================================================

Private Sub AssertEq(ByVal actual As Variant, ByVal expected As Variant, ByVal label As String)
    If IsError(actual) Or IsError(expected) Then
        Err.Raise vbObjectError + 513, "AmnroTests", label & ": unexpected error value"
    End If
    If CStr(actual) <> CStr(expected) Then
        Err.Raise vbObjectError + 513, "AmnroTests", label & ": expected [" & CStr(expected) & "] got [" & CStr(actual) & "]"
    End If
End Sub

Private Sub AssertTrue(ByVal cond As Boolean, ByVal label As String)
    If Not cond Then
        Err.Raise vbObjectError + 513, "AmnroTests", label & ": expected True"
    End If
End Sub

' @xlide-test
Public Sub Test_DRoot_Core()
    AssertEq AmnroModel.DRoot(0), 0, "DRoot(0)"
    AssertEq AmnroModel.DRoot(9), 9, "DRoot(9)"
    AssertEq AmnroModel.DRoot(99), 9, "DRoot(99)"
    AssertEq AmnroModel.DRoot(159), 6, "DRoot(159)"
    AssertEq AmnroModel.DRoot("123456789012345678901234567890"), 9, "DRoot 30-digit"
    AssertTrue IsError(AmnroModel.DRoot(1.5)), "DRoot(1.5) returns #VALUE!"
End Sub

' @xlide-test
Public Sub Test_DRootSigned_NegativeOrigin()
    AssertEq AmnroModel.DRootSigned(0), 0, "DRootSigned(0)"
    AssertEq AmnroModel.DRootSigned(6), 6, "DRootSigned(6)"
    AssertEq AmnroModel.DRootSigned(-6), 3, "DRootSigned(-6)"
    AssertEq AmnroModel.DRootSigned(-1), 8, "DRootSigned(-1)"
    AssertEq AmnroModel.DRootSigned(-9), 9, "DRootSigned(-9)"
    AssertEq AmnroModel.DRootSignedText(0), "0", "DRootSignedText(0)"
    AssertEq AmnroModel.DRootSignedText(6), "6", "DRootSignedText(6)"
    AssertEq AmnroModel.DRootSignedText(-6), "+3 (from -6)", "DRootSignedText(-6)"
    AssertEq AmnroModel.DRootSignedText(-1), "+8 (from -1)", "DRootSignedText(-1)"
End Sub

' @xlide-test
Public Sub Test_ZeroMapsToNineLetters()
    AssertEq AmnroModel.AlphabetLettersForRoot("English", 0), AmnroModel.AlphabetLettersForRoot("English", 9), "English 0=9"
    AssertEq AmnroModel.AlphabetLettersForRoot("Greek", 0), AmnroModel.AlphabetLettersForRoot("Greek", 9), "Greek 0=9"
    AssertEq AmnroModel.AlphabetLettersForRoot("Hebrew", 0), AmnroModel.AlphabetLettersForRoot("Hebrew", 9), "Hebrew 0=9"
    AssertEq AmnroModel.AlphabetLettersForRoot("English", 0), "I, R", "English 0 -> I, R"
    AssertEq AmnroModel.AlphabetLetterAtLevel("English", 0, 1), "I", "Level 1 of 0 -> I"
    AssertEq AmnroModel.AlphabetLetterAtLevel("English", 0, 2), "R", "Level 2 of 0 -> R"
End Sub

' @xlide-test
Public Sub Test_Tokenizer_SignsDecimalsPaddingBigInt()
    Dim texts(1 To 8) As String
    Dim rows(1 To 8) As Long
    Dim cols(1 To 8) As Long
    Dim toks() As String
    Dim tokCount As Long

    ' Row 3: - 1 2  (gap)  1 . 5
    texts(1) = "-": rows(1) = 3: cols(1) = 3
    texts(2) = "1": rows(2) = 3: cols(2) = 4
    texts(3) = "2": rows(3) = 3: cols(3) = 5
    texts(4) = "1": rows(4) = 3: cols(4) = 7
    texts(5) = ".": rows(5) = 3: cols(5) = 8
    texts(6) = "5": rows(6) = 3: cols(6) = 9
    ' Row 4: 0 2
    texts(7) = "0": rows(7) = 4: cols(7) = 3
    texts(8) = "2": rows(8) = 4: cols(8) = 4

    AmnroModel.TokenizeCells texts, rows, cols, 8, toks, tokCount
    AssertEq tokCount, 3, "tokCount"
    AssertEq toks(1), "-12", "separate minus sign"
    AssertEq toks(2), "1.5", "separate decimal point"
    AssertEq toks(3), "02", "leading zero preserved"
End Sub

' @xlide-test
Public Sub Test_BigIntAdditionAndOpposite()
    AssertEq AmnroModel.AddBigIntStrings("2147483647", "2147483647"), "4294967294", ">2^31 sum"
    AssertEq AmnroModel.AddBigIntStrings("-6", "0"), "-6", "neg sum"
    AssertEq AmnroModel.Opposite(0), 9, "Opposite(0)"
    AssertEq AmnroModel.Opposite(9), 0, "Opposite(9)"
    AssertEq AmnroModel.Opposite("02"), "97", "Opposite padded"
End Sub

' @xlide-test
Public Sub Test_ModelFunctionsAndInvariants()
    Dim dbl As Variant
    Dim hlv As Variant
    Dim fam As Variant

    dbl = AmnroModel.DoublingSeq(1, 6, True)
    AssertEq dbl(1, 1), 1, "Doubling 1"
    AssertEq dbl(1, 6), 5, "Doubling 6"

    hlv = AmnroModel.HalvingSeq(1, 6)
    AssertEq hlv(1, 1), 1, "Halving 1"
    AssertEq hlv(1, 2), 5, "Halving 2"

    AssertTrue CBool(AmnroModel.CheckTriadBalance("48372615")), "Triad balance 48372615"
    AssertTrue Not CBool(AmnroModel.CheckTriadBalance("1239")), "Triad balance fails random"

    AssertEq AmnroModel.Reset90(103), 13, "Reset90(103)"
    AssertEq AmnroModel.Reset90(105), 15, "Reset90(105)"
    AssertEq AmnroModel.Reset90(91), 91, "Reset90(91)"

    AssertEq AmnroModel.ReduceFrontKeepOnes(159), 69, "ReduceFrontKeepOnes(159)"
    AssertEq AmnroModel.WordValue("STELLA", "English", "ordinal"), 69, "WordValue STELLA"

    fam = AmnroModel.StepBy9Family(1, 2)
    AssertEq UBound(fam, 2), 11, "StepBy9 2-digit count"
    AssertEq fam(1, 1), "01", "StepBy9 first"
    AssertEq fam(1, 11), "91", "StepBy9 last"

    AssertTrue CBool(AmnroModel.MidyCheck("142857")), "Midy 1/7"
    AssertTrue InStr(1, CStr(AmnroModel.DecimalLoop(7, 1)), "142+857=999 OK") > 0, "DecimalLoop(7)"

    AssertTrue AmnroModel.CheckDigitOppositeInvariant(), "DigitOpposite invariant"
    AssertTrue AmnroModel.CheckDoubleReverseInvariant("01234567890123456789"), "DoubleReverse invariant"
    AssertTrue AmnroModel.CheckStepBy9Count(3), "StepBy9 3-digit count 111"
End Sub

' @xlide-test
Public Sub Test_StepFormulaAndValidation()
    Dim fAdd As String
    Dim fTimes As String
    Dim badRes As Variant
    Dim bigRes As Variant

    fAdd = DigitBoard.StepFormula("add", "3", "9", "11", False, True, False, True)
    AssertEq fAdd, "=AddSteps(3,9,11,FALSE,TRUE,FALSE,TRUE)", "StepFormula add emits all args"

    fTimes = DigitBoard.StepFormula("times", "8", "", "9", True, False, True, False)
    AssertEq fTimes, "=TimesSteps(8,9,TRUE,FALSE,TRUE,FALSE)", "StepFormula times emits all args"

    badRes = DigitBoard.AddSteps(1.5, 9, 5)
    AssertTrue IsError(badRes), "AddSteps rejects non-integer"

    bigRes = DigitBoard.AddSteps(1, 9, 111)
    AssertTrue IsArray(bigRes), "AddSteps supports 111 terms"
End Sub

' @xlide-test
Public Sub Test_JoinDigits_GroupsAndSign()
    Dim texts(1 To 9) As String
    Dim rows(1 To 9) As Long
    Dim cols(1 To 9) As Long
    Dim joins(1 To 9) As Long
    Dim toks() As String
    Dim flags() As Boolean
    Dim plain() As String
    Dim plainCount As Long
    Dim tokCount As Long

    ' Row 3: 1 4 (joined group 1) gap 5 6 (not joined) gap - 1 4 (joined group 2)
    texts(1) = "1": rows(1) = 3: cols(1) = 3: joins(1) = 1
    texts(2) = "4": rows(2) = 3: cols(2) = 4: joins(2) = 1
    texts(3) = "5": rows(3) = 3: cols(3) = 6
    texts(4) = "6": rows(4) = 3: cols(4) = 7
    texts(5) = "-": rows(5) = 3: cols(5) = 9
    texts(6) = "1": rows(6) = 3: cols(6) = 10: joins(6) = 2
    texts(7) = "4": rows(7) = 3: cols(7) = 11: joins(7) = 2
    ' Row 4: 0 7 (joined group 3, leading zero kept)
    texts(8) = "0": rows(8) = 4: cols(8) = 3: joins(8) = 3
    texts(9) = "7": rows(9) = 4: cols(9) = 4: joins(9) = 3

    AmnroModel.TokenizeCellsMarked texts, rows, cols, joins, True, 9, toks, flags, tokCount
    AssertEq tokCount, 4, "joined tokCount"
    AssertEq toks(1), "14", "joined 1,4 reads as 14"
    AssertTrue flags(1), "14 flagged joined"
    AssertEq toks(2), "56", "unjoined adjacent digits still one number"
    AssertTrue Not flags(2), "56 not flagged joined"
    AssertEq toks(3), "-14", "sign before joined group applies to whole number"
    AssertTrue flags(3), "-14 flagged joined"
    AssertEq toks(4), "07", "joined leading zero preserved"
    AssertTrue flags(4), "07 flagged joined"
    AssertEq AmnroModel.JoinedNumberText(toks, flags, tokCount), "14 (joined) 56 -14 (joined) 07 (joined)", "Facts joined text"

    ' Same cells without join groups: identical tokens (Split digits changes only the look/flag)
    AmnroModel.TokenizeCells texts, rows, cols, 9, plain, plainCount
    AssertEq plainCount, tokCount, "plain tokCount"
    AssertEq plain(1), "14", "plain 14"
    AssertEq plain(3), "-14", "plain -14"
End Sub

' @xlide-test
Public Sub Test_JoinDigits_Alignment()
    AssertEq AmnroModel.JoinAlignFor(1, 2), "right", "2-cell left cell right-aligned"
    AssertEq AmnroModel.JoinAlignFor(2, 2), "left", "2-cell right cell left-aligned"
    AssertEq AmnroModel.JoinAlignFor(1, 3), "right", "3-cell first"
    AssertEq AmnroModel.JoinAlignFor(2, 3), "center", "3-cell middle"
    AssertEq AmnroModel.JoinAlignFor(3, 3), "left", "3-cell last"
    AssertEq AmnroModel.JoinAlignFor(2, 4), "right", "4-cell second leans right"
    AssertEq AmnroModel.JoinAlignFor(3, 4), "left", "4-cell third leans left"
    AssertEq AmnroModel.JoinAlignFor(1, 1), "center", "single cell stays centered"
End Sub

' Tests for selecting only part of a joined group.
Private Function SelectedJoinFacts(ByVal chosen As String, ByVal preceding As String, ByRef signedTotal As String) As String
    ' In-memory board:
    ' Row 3: D=preceding  E=2 F=4 (group 1)  H=8
    ' Row 4: C=0 D=7 E=1 (group 2)
    Dim boardTexts(1 To 7) As String
    Dim boardRows(1 To 7) As Long
    Dim boardCols(1 To 7) As Long
    Dim boardJoin(1 To 7) As Long
    Dim gRows(1 To 2) As Long
    Dim gStart(1 To 2) As Long
    Dim gEnd(1 To 2) As Long
    Dim gSigns(1 To 2) As Boolean
    Dim picks() As String
    Dim idx As Long
    Dim i As Long
    Dim j As Long
    Dim rows() As Long
    Dim cols() As Long
    Dim outRows() As Long
    Dim outCols() As Long
    Dim n As Long
    Dim m As Long
    Dim texts() As String
    Dim joins() As Long
    Dim toks() As String
    Dim flags() As Boolean
    Dim tokCount As Long

    boardTexts(1) = preceding: boardRows(1) = 3: boardCols(1) = 4
    boardTexts(2) = "2": boardRows(2) = 3: boardCols(2) = 5: boardJoin(2) = 1
    boardTexts(3) = "4": boardRows(3) = 3: boardCols(3) = 6: boardJoin(3) = 1
    boardTexts(4) = "8": boardRows(4) = 3: boardCols(4) = 8
    boardTexts(5) = "0": boardRows(5) = 4: boardCols(5) = 3: boardJoin(5) = 2
    boardTexts(6) = "7": boardRows(6) = 4: boardCols(6) = 4: boardJoin(6) = 2
    boardTexts(7) = "1": boardRows(7) = 4: boardCols(7) = 5: boardJoin(7) = 2
    gRows(1) = 3: gStart(1) = 5: gEnd(1) = 6: gSigns(1) = (preceding = "+" Or preceding = "-")
    gRows(2) = 4: gStart(2) = 3: gEnd(2) = 5: gSigns(2) = False

    picks = Split(chosen, ",")
    n = UBound(picks) - LBound(picks) + 1
    ReDim rows(1 To n)
    ReDim cols(1 To n)
    For i = 1 To n
        idx = CLng(picks(LBound(picks) + i - 1))
        rows(i) = boardRows(idx)
        cols(i) = boardCols(idx)
    Next i
    AmnroModel.ExpandJoinedCoordinates rows, cols, n, gRows, gStart, gEnd, gSigns, 2, outRows, outCols, m
    ReDim texts(1 To m)
    ReDim joins(1 To m)
    For i = 1 To m
        For j = 1 To 7
            If boardRows(j) = outRows(i) And boardCols(j) = outCols(i) Then
                texts(i) = boardTexts(j)
                joins(i) = boardJoin(j)
            End If
        Next j
    Next i
    AmnroModel.TokenizeCellsMarked texts, outRows, outCols, joins, True, m, toks, flags, tokCount
    signedTotal = "0"
    For i = 1 To tokCount
        signedTotal = AmnroModel.AddBigIntStrings(signedTotal, toks(i))
    Next i
    If tokCount > 0 Then
        SelectedJoinFacts = AmnroModel.JoinedNumberText(toks, flags, tokCount)
    End If
End Function

' @xlide-test
Public Sub Test_JoinDigits_PartialSelectionReadsWholeGroup()
    Dim total As String

    AssertEq SelectedJoinFacts("2", "", total), "24 (joined)", "first digit reads whole group"
    AssertEq total, "24", "first digit signed sum"
    AssertEq SelectedJoinFacts("3", "", total), "24 (joined)", "second digit reads whole group"
    AssertEq total, "24", "second digit signed sum"
    AssertEq SelectedJoinFacts("3,2", "", total), "24 (joined)", "both digits counted once"
    AssertEq total, "24", "both digits signed sum"
    AssertEq SelectedJoinFacts("5", "", total), "071 (joined)", "three-digit group first cell"
    AssertEq SelectedJoinFacts("6", "", total), "071 (joined)", "three-digit group middle cell"
    AssertEq SelectedJoinFacts("7", "", total), "071 (joined)", "three-digit group last cell"
    AssertEq SelectedJoinFacts("7,3,6,4,2", "", total), "24 (joined) 8 071 (joined)", "multiple partial groups"
    AssertEq total, "103", "multiple groups signed sum"
    AssertEq SelectedJoinFacts("3", "-", total), "-24 (joined)", "preceding minus included"
    AssertEq total, "-24", "negative signed sum"
    AssertEq AmnroModel.DRootSignedText(total), "+3 (from -24)", "negative joined root"
    AssertEq SelectedJoinFacts("1,2,3", "-", total), "-24 (joined)", "sign already selected counted once"
    AssertEq SelectedJoinFacts("2", "+", total), "+24 (joined)", "preceding plus included"
    AssertEq SelectedJoinFacts("3", "9", total), "24 (joined)", "unselected neighbouring digit not added"
    AssertEq SelectedJoinFacts("4", "-", total), "8", "unjoined selection unchanged"
    AssertEq total, "8", "unjoined signed sum"
End Sub

Private Sub TokenizeTestChars(ByVal raw As String, ByRef toks() As String, ByRef flags() As Boolean, ByRef tokCount As Long)
    ' Characters after "|" start a new joined group; "#" ends joined text.
    ' Example: "12|12" -> two adjacent joined numbers.
    Dim parts() As String
    Dim texts() As String
    Dim rows() As Long
    Dim cols() As Long
    Dim joins() As Long
    Dim n As Long
    Dim g As Long
    Dim i As Long

    parts = Split(raw, "|")
    ReDim texts(1 To Len(raw))
    ReDim rows(1 To Len(raw))
    ReDim cols(1 To Len(raw))
    ReDim joins(1 To Len(raw))
    For g = LBound(parts) To UBound(parts)
        For i = 1 To Len(parts(g))
            n = n + 1
            texts(n) = Mid$(parts(g), i, 1)
            rows(n) = 3
            cols(n) = n + 2
            joins(n) = g - LBound(parts) + 1
        Next i
    Next g
    AmnroModel.TokenizeCellsMarked texts, rows, cols, joins, True, n, toks, flags, tokCount
End Sub

' @xlide-test
Public Sub Test_JoinedResults_WholeSumAndProduct()
    Dim toks() As String
    Dim flags() As Boolean
    Dim n As Long
    Dim prodLine As String
    Dim vals(1 To 2) As String

    TokenizeTestChars "12|12", toks, flags, n
    AssertEq n, 2, "adjacent joined results stay separate"
    AssertEq toks(1), "12", "first joined result"
    AssertEq toks(2), "12", "second joined result"
    AssertEq AmnroModel.WholeSum(toks, n), "24", "12 + 12 = 24"
    AssertEq AmnroModel.WholeProduct(toks, n), "144", "12 * 12 = 144"
    AssertEq AmnroModel.WholeArithmeticLine(toks, n, prodLine), "total 12 + 12 = 24", "Facts whole total"
    AssertEq prodLine, "product 12 * 12 = 144", "Facts whole product"

    TokenizeTestChars "-12|112|1.25", toks, flags, n
    AssertEq n, 3, "signed and decimal joined results"
    AssertEq toks(1), "-12", "sign remains attached"
    AssertEq toks(3), "1.25", "decimal remains one number"

    vals(1) = "-12": vals(2) = "112"
    AssertEq AmnroModel.WholeArithmeticLine(vals, 2, prodLine), "total -12 + 112 = 100", "negative operand total"
    AssertEq prodLine, "product (-12) * 112 = -1344", "negative operand product"
    vals(1) = "112": vals(2) = "-112"
    AssertEq AmnroModel.WholeArithmeticLine(vals, 2, prodLine), "total 112 - 112 = 0", "subtract negative operand"
    vals(1) = "12345678901234567890": vals(2) = "100"
    AssertEq AmnroModel.WholeProduct(vals, 2), "1234567890123456789000", "big product"
    vals(1) = "0": vals(2) = "-5"
    AssertEq AmnroModel.WholeProduct(vals, 2), "0", "zero product"
    vals(1) = "1.5": vals(2) = "2"
    AssertEq AmnroModel.WholeSum(vals, 2), CStr(3.5), "decimal sum"
    AssertEq AmnroModel.WholeProduct(vals, 2), "3", "decimal product"

    TokenizeTestChars "112", toks, flags, n
    AssertEq AmnroModel.WholeArithmeticLine(toks, n, prodLine), "total = 112", "single joined number"
    AssertEq prodLine, "", "single number has no product"
End Sub

Private Function TestStepWidth(ByVal preview As String, ByVal wantGap As Boolean) As Long
    Dim parts() As String
    Dim i As Long
    Dim width As Long

    parts = Split(preview, " ")
    For i = LBound(parts) To UBound(parts)
        width = width + Len(parts(i))
    Next i
    If wantGap Then width = width + UBound(parts) - LBound(parts)
    TestStepWidth = width
End Function

' @xlide-test
Public Sub Test_Board_99By99()
    Dim ws As Worksheet
    Dim board As Range
    Dim i As Long
    Dim firstRow As Long
    Dim firstCol As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim preview As String
    Dim width As Long

    firstRow = DigitBoard.FIRST_BOARD_ROW
    firstCol = DigitBoard.FIRST_DIGIT_COL
    lastRow = firstRow + DigitBoard.BOARD_ROWS - 1
    lastCol = firstCol + DigitBoard.DIGIT_COLS - 1

    AssertEq DigitBoard.DIGIT_COLS, 99, "board columns"
    AssertEq DigitBoard.BOARD_ROWS, 99, "board rows"
    AssertEq DigitBoard.BoardAddress(), "B3:CV101", "board address"
    AssertEq DigitBoard.BoardDescription(), "99x99 board (B3:CV101)", "board description"
    AssertEq DigitBoard.BoardStartAddress(), "B3", "board start"

    AssertTrue DigitBoard.BoardContains(firstRow, firstCol, lastRow, lastCol), "whole board is inside"
    AssertTrue DigitBoard.BoardContains(101, 100, 101, 100), "CV101 is inside"
    AssertTrue Not DigitBoard.BoardContains(101, 101, 101, 101), "CW101 is outside"
    AssertTrue Not DigitBoard.BoardContains(2, 3, 2, 3), "row above board"
    AssertTrue DigitBoard.BoardContains(3, 2, 3, 4), "column B is the first board column"
    AssertTrue Not DigitBoard.BoardContains(3, 1, 3, 2), "column A is outside the board"
    AssertTrue Not DigitBoard.BoardContains(102, 3, 102, 3), "row below board"
    AssertTrue Not DigitBoard.BoardContains(101, 99, 101, 101), "past right edge"

    For i = 1 To 4
        Set ws = ThisWorkbook.Worksheets("Board " & CStr(i))
        Set board = DigitBoard.BoardRange(ws)
        AssertEq board.Address(False, False), "B3:CV101", ws.Name & " range"
        AssertEq board.Rows.Count, 99, ws.Name & " rows"
        AssertEq board.Columns.Count, 99, ws.Name & " columns"
        AssertEq ws.Range("B1").MergeArea.Address(False, False), "B1:CV1", ws.Name & " title"
        AssertEq ws.Range("CV101").NumberFormat, "@", ws.Name & " last cell text format"
        AssertEq ws.Range("B101").Borders(xlEdgeLeft).LineStyle, xlContinuous, ws.Name & " first column border"
        AssertTrue Abs(ws.Columns("CV").ColumnWidth - ws.Columns("B").ColumnWidth) < 0.01, ws.Name & " column width"
        AssertTrue ws.Columns("CW").ColumnWidth < 5, ws.Name & " right margin"
        AssertTrue Abs(ws.Rows(101).RowHeight - 67.5) < 0.01, ws.Name & " row height"
    Next i

    preview = DigitBoard.StepPreview("add", "14", "14", "14", False)
    AssertEq preview, "14 28 42 56 70 84 98 112 126 140 154 168 182 196", "14 add 14, 14 times"
    width = TestStepWidth(preview, False)
    AssertEq width, 35, "14 added repeatedly uses 35 cells"
    AssertTrue width > 30, "example exceeded the old board"
    AssertTrue DigitBoard.BoardContains(firstRow, firstCol, firstRow, firstCol + width - 1), "example fits across"
    AssertEq ws.Cells(firstRow, firstCol + width - 1).Address(False, False), "AJ3", "example end cell"
    width = TestStepWidth(preview, True)
    AssertEq width, 48, "example with gaps"
    AssertTrue DigitBoard.BoardContains(lastRow, firstCol, lastRow, firstCol + width - 1), "example with gaps fits last row"
    AssertTrue DigitBoard.BoardContains(lastRow - 13, lastCol - 2, lastRow, lastCol), "example fits downward"
End Sub

Private Function TestStepsFit(ByVal r As Long, ByVal c As Long, ByVal preview As String, ByVal wantGap As Boolean, ByVal wantDown As Boolean, ByVal wantStack As Boolean, ByRef endRow As Long, ByRef endCol As Long) As Boolean
    Dim texts() As String
    Dim i As Long
    Dim parts() As String

    parts = Split(preview, " ")
    ReDim texts(1 To UBound(parts) + 1)
    For i = 0 To UBound(parts)
        texts(i + 1) = parts(i)
    Next i
    DigitBoard.StepWriteBounds r, c, texts, UBound(texts), wantGap, wantDown, wantStack, endRow, endCol
    TestStepsFit = DigitBoard.BoardContains(r, c, endRow, endCol)
End Function

' @xlide-test
Public Sub Test_Board_FirstAndLastEdges()
    Dim firstRow As Long
    Dim firstCol As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim endRow As Long
    Dim endCol As Long
    Dim preview As String
    Dim width As Long
    Dim kindIndex As Long
    Dim gapIndex As Long
    Dim ws As Worksheet
    Dim active As Object
    Dim eventsWere As Boolean
    Dim kind As String
    Dim wantGap As Boolean
    Dim alertsWere As Boolean
    Dim errNumber As Long
    Dim errText As String

    firstRow = DigitBoard.FIRST_BOARD_ROW
    firstCol = DigitBoard.FIRST_DIGIT_COL
    lastRow = firstRow + DigitBoard.BOARD_ROWS - 1
    lastCol = firstCol + DigitBoard.DIGIT_COLS - 1

    For kindIndex = 1 To 2
        If kindIndex = 1 Then
            kind = "add"
            preview = DigitBoard.StepPreview(kind, "14", "14", "14", False)
        Else
            kind = "times"
            preview = DigitBoard.StepPreview(kind, "14", "", "14", False)
        End If
        For gapIndex = 0 To 1
            wantGap = (gapIndex = 1)
            width = TestStepWidth(preview, wantGap)

            AssertTrue TestStepsFit(firstRow, firstCol, preview, wantGap, False, False, endRow, endCol), kind & " starts at B3"
            AssertEq endRow, firstRow, kind & " first row unchanged"
            AssertEq endCol, firstCol + width - 1, kind & " exact horizontal end"

            AssertTrue TestStepsFit(firstRow, lastCol - width + 1, preview, wantGap, False, False, endRow, endCol), kind & " reaches last column"
            AssertEq endCol, lastCol, kind & " ends in CV"
            AssertTrue Not TestStepsFit(firstRow, lastCol - width + 2, preview, wantGap, False, False, endRow, endCol), kind & " rejects past CV"
            AssertTrue Not TestStepsFit(firstRow, firstCol - 1, preview, wantGap, False, False, endRow, endCol), kind & " rejects column A"

            AssertTrue TestStepsFit(firstRow, firstCol, preview, wantGap, True, False, endRow, endCol), kind & " down from B3"
            AssertEq endRow, firstRow + 13 + 13 * gapIndex, kind & " downward rows"
            AssertTrue TestStepsFit(lastRow - (13 + 13 * gapIndex), firstCol, preview, wantGap, True, False, endRow, endCol), kind & " reaches last row"
            AssertEq endRow, lastRow, kind & " ends in row 101"
            AssertTrue Not TestStepsFit(lastRow - (13 + 13 * gapIndex) + 1, firstCol, preview, wantGap, True, False, endRow, endCol), kind & " rejects past row 101"

            AssertTrue TestStepsFit(firstRow, lastCol, preview, wantGap, True, True, endRow, endCol), kind & " stacked digits in last column"
            AssertEq endRow, firstRow + width - 1, kind & " stacked end"
            AssertTrue TestStepsFit(lastRow - width + 1, firstCol, preview, wantGap, True, True, endRow, endCol), kind & " stacked to last row"
            AssertEq endCol, firstCol, kind & " stacked keeps first column"
            AssertTrue Not TestStepsFit(lastRow - width + 2, firstCol, preview, wantGap, True, True, endRow, endCol), kind & " stacked rejects past row 101"
        Next gapIndex
    Next kindIndex

    ' Expand, Rotate and PlaceNumber edge coordinates.
    AssertTrue DigitBoard.BoardContains(firstRow, firstCol, firstRow, firstCol + 99 - 1), "expand full first row"
    AssertTrue DigitBoard.BoardContains(firstRow, firstCol, lastRow, firstCol), "rotate full first row into first column"
    AssertTrue Not DigitBoard.BoardContains(firstRow, firstCol - 1, firstRow, firstCol), "rotate into column A is rejected"
    AssertTrue DigitBoard.BoardContains(lastRow, lastCol - 99 + 1, lastRow, lastCol), "PlaceNumber fills last row"
    AssertTrue DigitBoard.BoardContains(firstRow + DigitBoard.BOARD_ROWS - 1, firstCol, lastRow, firstCol), "PlaceNumber first column"

    ' Sum/product placement: cells outside the board must not block edge columns.
    Set active = ActiveSheet
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Cells(firstRow, firstCol - 1).Value = "+"
    ws.Cells(firstRow, lastCol + 1).Value = "x"
    AssertTrue DigitBoard.FreeResultPosition(ws, firstRow, firstCol, 2), "margin in A does not block B"
    AssertTrue DigitBoard.FreeResultPosition(ws, firstRow, lastCol - 1, 2), "margin does not block CV"
    AssertTrue DigitBoard.FreeResultPosition(ws, firstRow, firstCol, 99), "full-width result fits"
    AssertTrue DigitBoard.FreeResultPosition(ws, lastRow, firstCol, 2), "result can use last row"
    AssertTrue Not DigitBoard.FreeResultPosition(ws, firstRow, firstCol - 1, 2), "result cannot use column A"
    AssertTrue Not DigitBoard.FreeResultPosition(ws, firstRow, lastCol, 2), "result cannot pass last column"
    ws.Cells(firstRow, firstCol + 2).Value = "5"
    AssertTrue Not DigitBoard.FreeResultPosition(ws, firstRow, firstCol, 2), "adjacent board digit still separates results"
Cleanup:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then
        alertsWere = Application.DisplayAlerts
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = alertsWere
    End If
    If Not active Is Nothing Then active.Activate
    Application.EnableEvents = eventsWere
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, "AmnroTests", errText
End Sub

' @xlide-test
Public Sub Test_StepsForm_StartColumnsPadAndGap()
    Dim ws As Worksheet
    Dim previousSheet As Object
    Dim previousSelection As Object
    Dim eventsWere As Boolean
    Dim r As Long
    Dim c As Long
    Dim padIndex As Long
    Dim gapIndex As Long
    Dim wantPad As Boolean
    Dim wantGap As Boolean
    Dim targetWs As Worksheet
    Dim startRow As Long
    Dim startCol As Long
    Dim endRow As Long
    Dim endCol As Long
    Dim texts() As String
    Dim textCount As Long
    Dim message As String
    Dim label As String
    Dim expectedCol As Long
    Dim expectedWidth As Long
    Dim i As Long
    Dim errNumber As Long
    Dim errText As String

    Set previousSheet = ActiveSheet
    Set previousSelection = Selection
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Board 4")
    ws.Activate

    ' B is the leftmost visible square; C and D are digit columns.
    For r = 3 To 4
        For c = 2 To 4
            For padIndex = 0 To 1
                For gapIndex = 0 To 1
                    wantPad = (padIndex = 1)
                    wantGap = (gapIndex = 1)
                    ws.Cells(r, c).Select
                    label = ws.Cells(r, c).Address(False, False) & " pad=" & CStr(wantPad) & " gap=" & CStr(wantGap)
                    message = DigitBoard.PrepareStepWrite("add", "14", "14", "30", wantPad, _
                                                          targetWs, startRow, startCol, texts, textCount)
                    AssertEq message, "", label & " input"
                    AssertEq targetWs.Name, ws.Name, label & " sheet"
                    expectedCol = c
                    AssertEq startRow, r, label & " row"
                    AssertEq startCol, expectedCol, label & " start column"
                    AssertEq textCount, 30, label & " term count"
                    AssertEq texts(1), "14", label & " first value"
                    AssertEq texts(30), "420", label & " last value"
                    For i = 1 To textCount
                        AssertEq texts(i), CStr(14 * i), label & " value"
                    Next i
                    DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, wantGap, False, False, endRow, endCol
                    expectedWidth = 83
                    If wantGap Then expectedWidth = 112
                    AssertEq endRow, r, label & " across stays in row"
                    AssertEq endCol, expectedCol + expectedWidth - 1, label & " end column"
                    AssertEq DigitBoard.BoardContains(startRow, startCol, endRow, endCol), Not wantGap, label & " fits"

                    ' A single-digit value must differ between pad on and pad off.
                    message = DigitBoard.PrepareStepWrite("add", "1", "1", "3", wantPad, _
                                                          targetWs, startRow, startCol, texts, textCount)
                    AssertEq message, "", label & " small input"
                    If wantPad Then
                        AssertEq texts(1), "01", label & " padded value"
                        DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, wantGap, False, False, endRow, endCol
                        expectedWidth = 6
                    Else
                        AssertEq texts(1), "1", label & " unpadded value"
                        DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, wantGap, False, False, endRow, endCol
                        expectedWidth = 3
                    End If
                    If wantGap Then expectedWidth = expectedWidth + 2
                    AssertEq startCol, expectedCol, label & " small start"
                    AssertEq endCol, expectedCol + expectedWidth - 1, label & " small end"
                    AssertTrue DigitBoard.BoardContains(startRow, startCol, endRow, endCol), label & " small sequence fits"
                Next gapIndex
            Next padIndex
        Next c
    Next r

    ' Downward steps from B begin at B.
    ws.Range("B4").Select
    message = DigitBoard.PrepareStepWrite("times", "14", "", "30", True, _
                                          targetWs, startRow, startCol, texts, textCount)
    AssertEq message, "", "downward input"
    AssertEq startCol, DigitBoard.FIRST_DIGIT_COL, "downward B stays B"
    DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, False, True, False, endRow, endCol
    AssertEq endRow, 33, "downward end row"
    AssertTrue DigitBoard.BoardContains(startRow, startCol, endRow, endCol), "downward steps fit"

    ' Column A stays outside the board.
    ws.Range("A4").Select
    message = DigitBoard.PrepareStepWrite("add", "14", "14", "30", True, _
                                          targetWs, startRow, startCol, texts, textCount)
    DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, False, False, False, endRow, endCol
    AssertEq startCol, 1, "A remains outside"
    AssertTrue Not DigitBoard.BoardContains(startRow, startCol, endRow, endCol), "A is rejected"

    ws.Range("B102").Select
    message = DigitBoard.PrepareStepWrite("add", "14", "14", "30", True, _
                                          targetWs, startRow, startCol, texts, textCount)
    DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, False, False, False, endRow, endCol
    AssertEq startCol, DigitBoard.FIRST_DIGIT_COL, "B below board stays B"
    AssertTrue Not DigitBoard.BoardContains(startRow, startCol, endRow, endCol), "B below board is rejected"

    ' The right margin is not a board start.
    ws.Range("CW4").Select
    message = DigitBoard.PrepareStepWrite("add", "14", "14", "30", True, _
                                          targetWs, startRow, startCol, texts, textCount)
    DigitBoard.StepWriteBounds startRow, startCol, texts, textCount, False, False, False, endRow, endCol
    AssertEq startCol, 101, "CW remains CW"
    AssertTrue Not DigitBoard.BoardContains(startRow, startCol, endRow, endCol), "right edge overflow is rejected"

    AssertEq DigitBoard.StepFormula("add", "14", "14", "30", False, True, False, False), _
             "=AddSteps(14,14,30,FALSE,TRUE,FALSE,FALSE)", "reported form settings"
Cleanup:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not previousSheet Is Nothing Then
        previousSheet.Activate
        If Not previousSelection Is Nothing Then previousSelection.Select
    End If
    Application.EnableEvents = eventsWere
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, "AmnroTests", errText
End Sub

' @xlide-test
Public Sub Test_DropDigit_RemovesOccurrences()
    Dim ws As Worksheet
    Dim previousSheet As Object
    Dim previousSelection As Object
    Dim eventsWere As Boolean
    Dim errNumber As Long
    Dim errText As String

    AssertEq DigitBoard.DropDigitFromText("1424", "4"), "12", "drop every 4"
    AssertEq DigitBoard.DropDigitFromText("1424", "1"), "424", "drop first digit"
    AssertEq DigitBoard.DropDigitFromText("1424", "9"), "1424", "absent digit stays"
    AssertEq DigitBoard.DropDigitFromText("444", "4"), "", "all digits dropped"
    AssertEq DigitBoard.DropDigitFromText("-14", "1"), "-4", "sign stays"
    AssertEq DigitBoard.DropDigitFromText("1.4", "1"), ".4", "decimal stays"
    AssertEq DigitBoard.DropDigitFromText("014", "0"), "14", "leading zero can be dropped"
    AssertEq DigitBoard.DropDigitFromText("404", "0"), "44", "interior zero"

    Set previousSheet = ActiveSheet
    Set previousSelection = Selection
    eventsWere = Application.EnableEvents
    On Error GoTo Cleanup
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Board 4")
    ws.Activate

    ws.Range("B6:E6").ClearContents
    ws.Range("B6").Value = "1"
    ws.Range("C6").Value = "4"
    ws.Range("D6").Value = "2"
    ws.Range("E6").Value = "4"
    ws.Range("B6:E6").Select
    DigitBoard.JoinSelectedDigits
    ws.Range("C6").Select
    DigitBoard.DropDigit "4"
    AssertEq CStr(ws.Range("B6").Value), "1", "joined drop keeps 1"
    AssertEq CStr(ws.Range("C6").Value), "2", "joined drop keeps 2"
    AssertEq Len(Trim$(CStr(ws.Range("D6").Value))), 0, "joined drop clears vacated cell"
    AssertEq Len(Trim$(CStr(ws.Range("E6").Value))), 0, "joined drop clears last cell"

    ws.Range("B8").Value = "1424"
    ws.Range("B8").Select
    DigitBoard.DropDigit "4"
    AssertEq CStr(ws.Range("B8").Value), "12", "single cell drop"

    ws.Range("B10").Value = "7"
    ws.Range("B10").Select
    DigitBoard.DropDigit "7"
    AssertEq Len(Trim$(CStr(ws.Range("B10").Value))), 0, "last digit clears the cell"

    ws.Range("B6:E6").ClearContents
    ws.Range("B8").ClearContents
    ws.Range("B10").ClearContents
Cleanup:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not previousSheet Is Nothing Then
        previousSheet.Activate
        If Not previousSelection Is Nothing Then previousSelection.Select
    End If
    Application.EnableEvents = eventsWere
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, "AmnroTests", errText
End Sub

Public Sub RunAllAmnroTests()
    Test_DRoot_Core
    Test_DRootSigned_NegativeOrigin
    Test_ZeroMapsToNineLetters
    Test_Tokenizer_SignsDecimalsPaddingBigInt
    Test_BigIntAdditionAndOpposite
    Test_ModelFunctionsAndInvariants
    Test_StepFormulaAndValidation
    Test_JoinDigits_GroupsAndSign
    Test_JoinDigits_Alignment
    Test_JoinDigits_PartialSelectionReadsWholeGroup
    Test_JoinedResults_WholeSumAndProduct
    Test_Board_99By99
    Test_Board_FirstAndLastEdges
    Test_StepsForm_StartColumnsPadAndGap
    Test_DropDigit_RemovesOccurrences
    MsgBox "All AmnroTests passed.", vbInformation, "AmnroTests"
End Sub
