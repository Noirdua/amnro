Attribute VB_Name = "AmnroModel"
Option Explicit

' =============================================================================
' AmnroModel: Pure arithmetic math-model functions, UDFs, tokenizer,
'             big-integer string helpers, alphabet lookups, and invariant checks.
' =============================================================================

Public Function IsWholeNumber(ByVal v As Double) As Boolean
    If Abs(v) > 9007199254740990# Then
        IsWholeNumber = False
        Exit Function
    End If
    IsWholeNumber = (v = Fix(v))
End Function

Public Function IsSignedIntString(ByVal raw As String) As Boolean
    Dim s As String
    Dim i As Long
    Dim startIdx As Long
    Dim code As Long

    s = Trim$(raw)
    If Len(s) = 0 Then Exit Function
    startIdx = 1
    If Left$(s, 1) = "+" Or Left$(s, 1) = "-" Then
        startIdx = 2
    End If
    If startIdx > Len(s) Then Exit Function
    For i = startIdx To Len(s)
        code = Asc(Mid$(s, i, 1))
        If code < 48 Or code > 57 Then Exit Function
    Next i
    IsSignedIntString = True
End Function

Public Function IsSignedNumberString(ByVal raw As String) As Boolean
    Dim s As String
    Dim i As Long
    Dim startIdx As Long
    Dim code As Long
    Dim seenDot As Boolean
    Dim seenDigit As Boolean

    s = Trim$(raw)
    If Len(s) = 0 Then Exit Function
    startIdx = 1
    If Left$(s, 1) = "+" Or Left$(s, 1) = "-" Then
        startIdx = 2
    End If
    If startIdx > Len(s) Then Exit Function
    For i = startIdx To Len(s)
        code = Asc(Mid$(s, i, 1))
        If code >= 48 And code <= 57 Then
            seenDigit = True
        ElseIf code = 46 Then
            If seenDot Then Exit Function
            seenDot = True
        Else
            Exit Function
        End If
    Next i
    IsSignedNumberString = seenDigit
End Function

Public Function ExtractUnsignedDigits(ByVal raw As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim outStr As String

    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        code = Asc(ch)
        If code >= 48 And code <= 57 Then
            outStr = outStr & ch
        End If
    Next i
    ExtractUnsignedDigits = outStr
End Function

Public Function DigitStringSum(ByVal digitStr As String) As Long
    Dim i As Long
    Dim code As Long
    Dim total As Long

    For i = 1 To Len(digitStr)
        code = Asc(Mid$(digitStr, i, 1))
        If code >= 48 And code <= 57 Then
            total = total + (code - 48)
        End If
    Next i
    DigitStringSum = total
End Function

Private Function NormalizeIntInput(ByVal n As Variant, ByRef outStr As String) As Boolean
    Dim d As Double
    Dim s As String

    If IsError(n) Or IsEmpty(n) Then Exit Function
    If VarType(n) = vbString Then
        s = Trim$(CStr(n))
        If Not IsSignedIntString(s) Then Exit Function
        outStr = s
        NormalizeIntInput = True
        Exit Function
    End If
    If IsNumeric(n) Then
        d = CDbl(n)
        If Not IsWholeNumber(d) Then Exit Function
        outStr = Format$(d, "0")
        NormalizeIntInput = True
    End If
End Function

Private Function DigitMod9(ByVal digitsOnly As String) As Long
    Dim i As Long
    Dim remVal As Long
    Dim code As Long

    For i = 1 To Len(digitsOnly)
        code = Asc(Mid$(digitsOnly, i, 1))
        If code >= 48 And code <= 57 Then
            remVal = (remVal * 10 + (code - 48)) Mod 9
        End If
    Next i
    DigitMod9 = remVal
End Function

Private Function AllZeros(ByVal digitsOnly As String) As Boolean
    Dim i As Long

    If Len(digitsOnly) = 0 Then
        AllZeros = True
        Exit Function
    End If
    For i = 1 To Len(digitsOnly)
        If Mid$(digitsOnly, i, 1) <> "0" Then
            AllZeros = False
            Exit Function
        End If
    Next i
    AllZeros = True
End Function

Public Function DRoot(ByVal n As Variant) As Variant
    Dim norm As String
    Dim digitsOnly As String
    Dim remVal As Long

    If Not NormalizeIntInput(n, norm) Then
        DRoot = CVErr(xlErrValue)
        Exit Function
    End If
    digitsOnly = ExtractUnsignedDigits(norm)
    If AllZeros(digitsOnly) Then
        DRoot = 0&
        Exit Function
    End If
    remVal = DigitMod9(digitsOnly)
    If remVal = 0 Then
        DRoot = 9&
    Else
        DRoot = remVal
    End If
End Function

Public Function DRootSigned(ByVal n As Variant) As Variant
    Dim norm As String
    Dim digitsOnly As String
    Dim remVal As Long
    Dim isNeg As Boolean

    If Not NormalizeIntInput(n, norm) Then
        DRootSigned = CVErr(xlErrValue)
        Exit Function
    End If
    isNeg = (Left$(norm, 1) = "-")
    digitsOnly = ExtractUnsignedDigits(norm)
    If AllZeros(digitsOnly) Then
        DRootSigned = 0&
        Exit Function
    End If
    remVal = DigitMod9(digitsOnly)
    If Not isNeg Then
        If remVal = 0 Then
            DRootSigned = 9&
        Else
            DRootSigned = remVal
        End If
    Else
        If remVal = 0 Then
            DRootSigned = 9&
        Else
            DRootSigned = 9& - remVal
        End If
    End If
End Function

Public Function DRootSignedText(ByVal n As Variant) As Variant
    Dim norm As String
    Dim digitsOnly As String
    Dim wrapped As Variant
    Dim isNeg As Boolean
    Dim cleanMag As String

    If Not NormalizeIntInput(n, norm) Then
        DRootSignedText = CVErr(xlErrValue)
        Exit Function
    End If
    isNeg = (Left$(norm, 1) = "-")
    digitsOnly = ExtractUnsignedDigits(norm)
    If AllZeros(digitsOnly) Then
        DRootSignedText = "0"
        Exit Function
    End If
    wrapped = DRootSigned(norm)
    If IsError(wrapped) Then
        DRootSignedText = wrapped
        Exit Function
    End If
    If Not isNeg Then
        DRootSignedText = CStr(wrapped)
    Else
        cleanMag = StripLeadingZeros(digitsOnly)
        DRootSignedText = "+" & CStr(wrapped) & " (from -" & cleanMag & ")"
    End If
End Function

Public Function OppositeDigitString(ByVal raw As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim outStr As String

    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        code = Asc(ch)
        If code >= 48 And code <= 57 Then
            outStr = outStr & CStr(9 - (code - 48))
        ElseIf ch = "+" Or ch = "-" Or ch = "." Then
            outStr = outStr & ch
        End If
    Next i
    OppositeDigitString = outStr
End Function

Public Function Opposite(ByVal d As Variant) As Variant
    Dim norm As String
    Dim digitsOnly As String
    Dim isNeg As Boolean
    Dim comp As String

    If Not NormalizeIntInput(d, norm) Then
        Opposite = CVErr(xlErrValue)
        Exit Function
    End If
    isNeg = (Left$(norm, 1) = "-")
    digitsOnly = ExtractUnsignedDigits(norm)
    If Len(digitsOnly) = 1 And Not isNeg And VarType(d) <> vbString Then
        Opposite = 9& - CLng(digitsOnly)
        Exit Function
    End If
    comp = OppositeDigitString(digitsOnly)
    If isNeg Then
        Opposite = "-" & comp
    Else
        Opposite = comp
    End If
End Function

Public Function ReverseDigitString(ByVal raw As String) As String
    Dim s As String
    Dim signPrefix As String
    Dim body As String
    Dim i As Long
    Dim outStr As String

    s = Trim$(raw)
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = "+" Or Left$(s, 1) = "-" Then
        signPrefix = Left$(s, 1)
        body = Mid$(s, 2)
    Else
        body = s
    End If
    For i = Len(body) To 1 Step -1
        outStr = outStr & Mid$(body, i, 1)
    Next i
    ReverseDigitString = signPrefix & outStr
End Function

Public Function ReduceFrontKeepOnes(ByVal n As Variant) As Variant
    Dim norm As String
    Dim digitsOnly As String
    Dim isNeg As Boolean
    Dim frontPart As String
    Dim onesPart As String
    Dim frontRoot As Variant
    Dim resText As String

    If Not NormalizeIntInput(n, norm) Then
        ReduceFrontKeepOnes = CVErr(xlErrValue)
        Exit Function
    End If
    isNeg = (Left$(norm, 1) = "-")
    digitsOnly = StripLeadingZeros(ExtractUnsignedDigits(norm))
    If Len(digitsOnly) <= 1 Then
        If isNeg And digitsOnly <> "0" Then
            ReduceFrontKeepOnes = -CLng(digitsOnly)
        Else
            ReduceFrontKeepOnes = CLng(digitsOnly)
        End If
        Exit Function
    End If
    frontPart = Left$(digitsOnly, Len(digitsOnly) - 1)
    onesPart = Right$(digitsOnly, 1)
    frontRoot = DRoot(frontPart)
    If IsError(frontRoot) Then
        ReduceFrontKeepOnes = frontRoot
        Exit Function
    End If
    resText = CStr(frontRoot) & onesPart
    If isNeg Then
        ReduceFrontKeepOnes = -CLng(resText)
    Else
        ReduceFrontKeepOnes = CLng(resText)
    End If
End Function

Public Function DoublingSeq(ByVal startVal As Double, ByVal count As Long, Optional ByVal rootsOnly As Boolean = True) As Variant
    Dim result() As Variant
    Dim i As Long
    Dim cur As Double
    Dim r As Long

    If Not IsWholeNumber(startVal) Or count < 1 Or count > 1000 Then
        DoublingSeq = CVErr(xlErrValue)
        Exit Function
    End If
    ReDim result(1 To 1, 1 To count)
    If rootsOnly Then
        r = CLng(DRoot(startVal))
        For i = 1 To count
            result(1, i) = r
            If r > 0 Then
                r = CLng(DRoot(r * 2))
            End If
        Next i
    Else
        cur = startVal
        For i = 1 To count
            result(1, i) = cur
            If i < count Then
                If Abs(cur) > 4503599627370495# Then
                    DoublingSeq = CVErr(xlErrNum)
                    Exit Function
                End If
                cur = cur * 2#
            End If
        Next i
    End If
    DoublingSeq = result
End Function

Public Function HalvingSeq(ByVal startVal As Double, ByVal count As Long) As Variant
    Dim result() As Variant
    Dim i As Long
    Dim r As Long

    If Not IsWholeNumber(startVal) Or count < 1 Or count > 1000 Then
        HalvingSeq = CVErr(xlErrValue)
        Exit Function
    End If
    ReDim result(1 To 1, 1 To count)
    r = CLng(DRoot(startVal))
    For i = 1 To count
        result(1, i) = r
        If r > 0 Then
            ' Halving mod 9 is multiplying by 5 (since 2 * 5 = 10 == 1 mod 9)
            r = CLng(DRoot(r * 5))
        End If
    Next i
    HalvingSeq = result
End Function

Public Function CheckTriadBalance(ByVal seqText As String) As Variant
    Dim digits As String
    Dim i As Long
    Dim a As Long
    Dim b As Long
    Dim c As Long
    Dim d As Long

    digits = ExtractUnsignedDigits(seqText)
    If Len(digits) < 4 Then
        CheckTriadBalance = CVErr(xlErrValue)
        Exit Function
    End If
    For i = 1 To Len(digits) - 3
        a = Asc(Mid$(digits, i, 1)) - 48
        b = Asc(Mid$(digits, i + 1, 1)) - 48
        c = Asc(Mid$(digits, i + 2, 1)) - 48
        d = Asc(Mid$(digits, i + 3, 1)) - 48
        If CLng(DRoot(a + d)) <> CLng(DRoot(b + c)) Then
            CheckTriadBalance = False
            Exit Function
        End If
    Next i
    CheckTriadBalance = True
End Function

Public Function Reset90(ByVal n As Double) As Variant
    Dim cur As Double

    If Not IsWholeNumber(n) Or n < 0 Then
        Reset90 = CVErr(xlErrValue)
        Exit Function
    End If
    cur = n
    Do While cur >= 100#
        cur = cur - 90#
    Loop
    Reset90 = cur
End Function

Public Function StepBy9Family(ByVal residue As Long, ByVal digits As Long) As Variant
    Dim maxVal As Long
    Dim count As Long
    Dim result() As Variant
    Dim i As Long
    Dim valNum As Long
    Dim fmt As String

    If residue < 1 Or residue > 9 Or digits < 1 Or digits > 4 Then
        StepBy9Family = CVErr(xlErrValue)
        Exit Function
    End If
    maxVal = 1
    For i = 1 To digits
        maxVal = maxVal * 10
    Next i
    maxVal = maxVal - 1
    count = maxVal \ 9
    fmt = String$(digits, "0")
    ReDim result(1 To 1, 1 To count)
    valNum = residue
    For i = 1 To count
        result(1, i) = Format$(valNum, fmt)
        valNum = valNum + 9
    Next i
    StepBy9Family = result
End Function

Public Function DecimalLoop(ByVal denom As Long, Optional ByVal numer As Long = 1) As Variant
    Dim remPos() As Long
    Dim digits() As String
    Dim remVal As Long
    Dim stepIdx As Long
    Dim startIdx As Long
    Dim i As Long
    Dim nonRep As String
    Dim repPart As String
    Dim halfLen As Long
    Dim h1 As String
    Dim h2 As String
    Dim sumStr As String
    Dim midyTag As String

    If denom < 2 Or numer < 1 Or denom > 10000 Then
        DecimalLoop = CVErr(xlErrValue)
        Exit Function
    End If
    ReDim remPos(0 To denom - 1)
    ReDim digits(1 To denom + 2)
    remVal = numer Mod denom
    If remVal = 0 Then
        DecimalLoop = "terminates (" & CStr(numer \ denom) & ")"
        Exit Function
    End If
    stepIdx = 0
    Do While remVal <> 0 And remPos(remVal) = 0
        stepIdx = stepIdx + 1
        remPos(remVal) = stepIdx
        remVal = remVal * 10
        digits(stepIdx) = CStr(remVal \ denom)
        remVal = remVal Mod denom
    Loop
    If remVal = 0 Then
        For i = 1 To stepIdx
            nonRep = nonRep & digits(i)
        Next i
        DecimalLoop = "terminates (" & CStr(numer \ denom) & "." & nonRep & ")"
        Exit Function
    End If
    startIdx = remPos(remVal)
    For i = startIdx To stepIdx
        repPart = repPart & digits(i)
    Next i
    If (Len(repPart) Mod 2) = 0 Then
        halfLen = Len(repPart) \ 2
        h1 = Left$(repPart, halfLen)
        h2 = Right$(repPart, halfLen)
        sumStr = AddPositiveDigitStrings(h1, h2)
        If CBool(MidyCheck(repPart)) Then
            midyTag = "Midy: " & h1 & "+" & h2 & "=" & sumStr & " OK"
        Else
            midyTag = "Midy: " & h1 & "+" & h2 & "=" & sumStr & " (not all 9s)"
        End If
    Else
        midyTag = "odd period"
    End If
    DecimalLoop = repPart & " (period " & CStr(Len(repPart)) & ", " & midyTag & ")"
End Function

Public Function MidyCheck(ByVal loopDigits As String) As Variant
    Dim clean As String
    Dim halfLen As Long
    Dim h1 As String
    Dim h2 As String
    Dim sumStr As String

    clean = ExtractUnsignedDigits(loopDigits)
    If Len(clean) < 2 Or (Len(clean) Mod 2) <> 0 Then
        MidyCheck = False
        Exit Function
    End If
    halfLen = Len(clean) \ 2
    h1 = Left$(clean, halfLen)
    h2 = Right$(clean, halfLen)
    sumStr = AddPositiveDigitStrings(h1, h2)
    MidyCheck = (sumStr = String$(halfLen, "9"))
End Function

' =============================================================================
' Arbitrary-precision signed integer string addition
' =============================================================================

Private Function StripLeadingZeros(ByVal digitsOnly As String) As String
    Dim i As Long

    For i = 1 To Len(digitsOnly) - 1
        If Mid$(digitsOnly, i, 1) <> "0" Then
            StripLeadingZeros = Mid$(digitsOnly, i)
            Exit Function
        End If
    Next i
    If Len(digitsOnly) = 0 Then
        StripLeadingZeros = "0"
    Else
        StripLeadingZeros = Right$(digitsOnly, 1)
    End If
End Function

Private Function ComparePositiveStrings(ByVal a As String, ByVal b As String) As Long
    Dim sa As String
    Dim sb As String

    sa = StripLeadingZeros(a)
    sb = StripLeadingZeros(b)
    If Len(sa) > Len(sb) Then
        ComparePositiveStrings = 1
    ElseIf Len(sa) < Len(sb) Then
        ComparePositiveStrings = -1
    ElseIf sa > sb Then
        ComparePositiveStrings = 1
    ElseIf sa < sb Then
        ComparePositiveStrings = -1
    Else
        ComparePositiveStrings = 0
    End If
End Function

Private Function AddPositiveDigitStrings(ByVal a As String, ByVal b As String) As String
    Dim ia As Long
    Dim ib As Long
    Dim carry As Long
    Dim da As Long
    Dim db As Long
    Dim s As Long
    Dim outStr As String

    ia = Len(a)
    ib = Len(b)
    Do While ia > 0 Or ib > 0 Or carry > 0
        da = 0
        db = 0
        If ia > 0 Then
            da = Asc(Mid$(a, ia, 1)) - 48
            ia = ia - 1
        End If
        If ib > 0 Then
            db = Asc(Mid$(b, ib, 1)) - 48
            ib = ib - 1
        End If
        s = da + db + carry
        outStr = CStr(s Mod 10) & outStr
        carry = s \ 10
    Loop
    If Len(outStr) = 0 Then outStr = "0"
    AddPositiveDigitStrings = outStr
End Function

Private Function SubPositiveDigitStrings(ByVal big As String, ByVal small As String) As String
    Dim ia As Long
    Dim ib As Long
    Dim borrow As Long
    Dim da As Long
    Dim db As Long
    Dim diff As Long
    Dim outStr As String

    ia = Len(big)
    ib = Len(small)
    Do While ia > 0
        da = Asc(Mid$(big, ia, 1)) - 48 - borrow
        ia = ia - 1
        db = 0
        If ib > 0 Then
            db = Asc(Mid$(small, ib, 1)) - 48
            ib = ib - 1
        End If
        If da < db Then
            da = da + 10
            borrow = 1
        Else
            borrow = 0
        End If
        diff = da - db
        outStr = CStr(diff) & outStr
    Loop
    SubPositiveDigitStrings = StripLeadingZeros(outStr)
End Function

Public Function AddBigIntStrings(ByVal aRaw As String, ByVal bRaw As String) As String
    Dim aNeg As Boolean
    Dim bNeg As Boolean
    Dim aMag As String
    Dim bMag As String
    Dim cmp As Long
    Dim res As String

    aRaw = Trim$(aRaw)
    bRaw = Trim$(bRaw)
    aNeg = (Left$(aRaw, 1) = "-")
    bNeg = (Left$(bRaw, 1) = "-")
    aMag = StripLeadingZeros(ExtractUnsignedDigits(aRaw))
    bMag = StripLeadingZeros(ExtractUnsignedDigits(bRaw))
    If aMag = "0" Then aNeg = False
    If bMag = "0" Then bNeg = False

    If aNeg = bNeg Then
        res = StripLeadingZeros(AddPositiveDigitStrings(aMag, bMag))
        If aNeg And res <> "0" Then
            AddBigIntStrings = "-" & res
        Else
            AddBigIntStrings = res
        End If
    Else
        cmp = ComparePositiveStrings(aMag, bMag)
        If cmp = 0 Then
            AddBigIntStrings = "0"
        ElseIf cmp > 0 Then
            res = SubPositiveDigitStrings(aMag, bMag)
            If aNeg Then
                AddBigIntStrings = "-" & res
            Else
                AddBigIntStrings = res
            End If
        Else
            res = SubPositiveDigitStrings(bMag, aMag)
            If bNeg Then
                AddBigIntStrings = "-" & res
            Else
                AddBigIntStrings = res
            End If
        End If
    End If
End Function

' =============================================================================
' Shared Tokenizer for Facts and Steps
' Combines adjacent same-row single-char cells (digits, leading +/-, decimal .)
' into signed number strings while preserving leading zeros and >32-bit length.
' =============================================================================

Private Function IsSingleDigitChar(ByVal s As String) As Boolean
    If Len(s) <> 1 Then Exit Function
    IsSingleDigitChar = (Asc(s) >= 48 And Asc(s) <= 57)
End Function

Private Function IsSingleSignChar(ByVal s As String) As Boolean
    IsSingleSignChar = (s = "+" Or s = "-")
End Function

Private Function IsSingleDotChar(ByVal s As String) As Boolean
    IsSingleDotChar = (s = ".")
End Function

Public Sub TokenizeCells(ByRef cellTexts() As String, ByRef cellRows() As Long, ByRef cellCols() As Long, ByVal cellCount As Long, ByRef tokTexts() As String, ByRef tokCount As Long)
    Dim noJoins() As Long
    Dim joinedFlags() As Boolean

    TokenizeCellsMarked cellTexts, cellRows, cellCols, noJoins, False, cellCount, tokTexts, joinedFlags, tokCount
End Sub

' Same tokenizer, plus join groups ("Join digits").
' cellJoin(i) is the join-group id of cell i (0 = not joined). Adjacent cells are
' still read as one number exactly as before; a token is flagged in tokJoined()
' when any of its cells belongs to a join group, so Facts can mark it "(joined)".
' A standalone +/- cell directly before a joined group stays attached to it,
' so "-" then joined 1,4 reads as -14 (joined).
Public Sub TokenizeCellsMarked(ByRef cellTexts() As String, ByRef cellRows() As Long, ByRef cellCols() As Long, ByRef cellJoin() As Long, ByVal hasJoins As Boolean, ByVal cellCount As Long, ByRef tokTexts() As String, ByRef tokJoined() As Boolean, ByRef tokCount As Long)
    Dim i As Long
    Dim txt As String
    Dim run As String
    Dim runRow As Long
    Dim runCol As Long
    Dim runJoined As Boolean
    Dim cap As Long

    tokCount = 0
    cap = 16
    ReDim tokTexts(1 To cap)
    ReDim tokJoined(1 To cap)
    run = ""
    runRow = 0
    runCol = 0
    runJoined = False

    For i = 1 To cellCount
        txt = Trim$(cellTexts(i))
        If Len(txt) = 0 Then
            FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
            runRow = 0
            runCol = 0
        ElseIf IsSingleDigitChar(txt) Or IsSingleSignChar(txt) Or IsSingleDotChar(txt) Then
            If Len(run) > 0 Then
                If cellRows(i) <> runRow Or cellCols(i) <> runCol + 1 Then
                    FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
                ElseIf IsSingleSignChar(txt) Then
                    FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
                ElseIf IsSingleDotChar(txt) And InStr(run, ".") > 0 Then
                    FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
                ElseIf hasJoins And i > 1 Then
                    ' Separate joined numbers remain separate even when written side by side.
                    If IsSingleDigitChar(txt) Then
                        If IsSingleDigitChar(Trim$(cellTexts(i - 1))) Then
                            If cellJoin(i) <> cellJoin(i - 1) Then
                                FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
                            End If
                        End If
                    End If
                End If
            End If
            run = run & txt
            runRow = cellRows(i)
            runCol = cellCols(i)
            If hasJoins Then
                If cellJoin(i) <> 0 Then runJoined = True
            End If
        Else
            FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
            runRow = 0
            runCol = 0
            If IsSignedNumberString(txt) Then
                AppendToken txt, tokTexts, tokCount, cap
                If tokCount > UBound(tokJoined) Then ReDim Preserve tokJoined(1 To tokCount)
                tokJoined(tokCount) = False
            End If
        End If
    Next i
    FlushTokenJoined run, runJoined, tokTexts, tokJoined, tokCount, cap
    If tokCount > 0 Then
        ReDim Preserve tokTexts(1 To tokCount)
        ReDim Preserve tokJoined(1 To tokCount)
    End If
End Sub

Private Sub FlushTokenJoined(ByRef run As String, ByRef runJoined As Boolean, ByRef tokTexts() As String, ByRef tokJoined() As Boolean, ByRef tokCount As Long, ByRef cap As Long)
    If Len(run) > 0 Then
        If IsSignedNumberString(run) Then
            AppendToken run, tokTexts, tokCount, cap
            If tokCount > UBound(tokJoined) Then ReDim Preserve tokJoined(1 To tokCount)
            tokJoined(tokCount) = runJoined
        End If
    End If
    run = ""
    runJoined = False
End Sub

' Expand a list of selected coordinates so every touched join group is included whole.
' gRows/gStart/gEnd describe the groups on one sheet; gHasSign(g) is True when the
' cell directly before group g holds a standalone + or -. Output is row/column
' ordered and contains each coordinate once. Selections touching no group are
' returned unchanged.
Public Sub ExpandJoinedCoordinates(ByRef rows() As Long, ByRef cols() As Long, ByVal cellCount As Long, ByRef gRows() As Long, ByRef gStart() As Long, ByRef gEnd() As Long, ByRef gHasSign() As Boolean, ByVal gCount As Long, ByRef outRows() As Long, ByRef outCols() As Long, ByRef outCount As Long)
    Dim i As Long
    Dim g As Long
    Dim c As Long
    Dim touched() As Boolean
    Dim anyTouched As Boolean
    Dim seen As Collection
    Dim cap As Long

    outCount = 0
    If gCount > 0 Then
        ReDim touched(1 To gCount)
        For g = 1 To gCount
            For i = 1 To cellCount
                If rows(i) = gRows(g) Then
                    If cols(i) >= gStart(g) And cols(i) <= gEnd(g) Then
                        touched(g) = True
                        anyTouched = True
                        Exit For
                    End If
                End If
            Next i
        Next g
    End If

    If Not anyTouched Then
        cap = cellCount
        If cap < 1 Then cap = 1
        ReDim outRows(1 To cap)
        ReDim outCols(1 To cap)
        For i = 1 To cellCount
            outRows(i) = rows(i)
            outCols(i) = cols(i)
        Next i
        outCount = cellCount
        Exit Sub
    End If

    cap = cellCount + 1
    For g = 1 To gCount
        If touched(g) Then cap = cap + (gEnd(g) - gStart(g) + 2)
    Next g
    ReDim outRows(1 To cap)
    ReDim outCols(1 To cap)
    Set seen = New Collection
    For i = 1 To cellCount
        AddUniqueCoordinate rows(i), cols(i), seen, outRows, outCols, outCount
    Next i
    For g = 1 To gCount
        If touched(g) Then
            If gHasSign(g) And gStart(g) > 1 Then
                AddUniqueCoordinate gRows(g), gStart(g) - 1, seen, outRows, outCols, outCount
            End If
            For c = gStart(g) To gEnd(g)
                AddUniqueCoordinate gRows(g), c, seen, outRows, outCols, outCount
            Next c
        End If
    Next g
    SortCoordinates outRows, outCols, outCount
End Sub

Private Sub AddUniqueCoordinate(ByVal r As Long, ByVal c As Long, ByVal seen As Collection, ByRef outRows() As Long, ByRef outCols() As Long, ByRef outCount As Long)
    Dim k As String
    Dim found As Boolean
    Dim unused As Variant

    k = CStr(r) & ":" & CStr(c)
    found = True
    On Error Resume Next
    unused = seen.Item(k)
    If Err.Number <> 0 Then
        found = False
        Err.Clear
    End If
    On Error GoTo 0
    If found Then Exit Sub
    seen.Add True, k
    outCount = outCount + 1
    outRows(outCount) = r
    outCols(outCount) = c
End Sub

Public Sub SortCellCoordinates(ByRef rows() As Long, ByRef cols() As Long, ByVal n As Long)
    SortCoordinates rows, cols, n
End Sub

Private Sub SortCoordinates(ByRef rows() As Long, ByRef cols() As Long, ByVal n As Long)
    Dim gap As Long
    Dim i As Long
    Dim j As Long
    Dim tr As Long
    Dim tc As Long
    Dim move As Boolean

    gap = n \ 2
    Do While gap > 0
        For i = gap + 1 To n
            tr = rows(i)
            tc = cols(i)
            j = i
            Do While j > gap
                move = False
                If rows(j - gap) > tr Then
                    move = True
                ElseIf rows(j - gap) = tr Then
                    If cols(j - gap) > tc Then move = True
                End If
                If Not move Then Exit Do
                rows(j) = rows(j - gap)
                cols(j) = cols(j - gap)
                j = j - gap
            Loop
            rows(j) = tr
            cols(j) = tc
        Next i
        gap = gap \ 2
    Loop
End Sub

' Whole-number arithmetic for Facts when joined numbers are selected.
Public Function WholeSum(ByRef toks() As String, ByVal n As Long) As String
    Dim i As Long
    Dim total As String
    Dim dbl As Double
    Dim hasDec As Boolean

    total = "0"
    For i = 1 To n
        If InStr(toks(i), ".") > 0 Then hasDec = True
    Next i
    For i = 1 To n
        If hasDec Then
            dbl = dbl + Val(toks(i))
        Else
            total = AddBigIntStrings(total, toks(i))
        End If
    Next i
    If hasDec Then
        WholeSum = CStr(dbl)
    Else
        WholeSum = total
    End If
End Function

Private Function MultiplySignedInts(ByVal aRaw As String, ByVal bRaw As String) As String
    Dim a As String
    Dim b As String
    Dim digits() As Long
    Dim i As Long
    Dim j As Long
    Dim carry As Long
    Dim v As Long
    Dim outStr As String
    Dim negative As Boolean

    a = ExtractUnsignedDigits(aRaw)
    b = ExtractUnsignedDigits(bRaw)
    If Len(a) = 0 Then a = "0"
    If Len(b) = 0 Then b = "0"
    ReDim digits(0 To Len(a) + Len(b) - 1)
    For i = 1 To Len(a)
        carry = 0
        For j = 1 To Len(b)
            v = digits(i + j - 2) + (Asc(Mid$(a, Len(a) - i + 1, 1)) - 48) * (Asc(Mid$(b, Len(b) - j + 1, 1)) - 48) + carry
            digits(i + j - 2) = v Mod 10
            carry = v \ 10
        Next j
        v = i + Len(b) - 1
        Do While carry > 0
            carry = carry + digits(v)
            digits(v) = carry Mod 10
            carry = carry \ 10
            v = v + 1
        Loop
    Next i
    For i = UBound(digits) To 0 Step -1
        outStr = outStr & CStr(digits(i))
    Next i
    outStr = StripLeadingZeros(outStr)
    negative = ((Left$(Trim$(aRaw), 1) = "-") Xor (Left$(Trim$(bRaw), 1) = "-"))
    If negative And outStr <> "0" Then outStr = "-" & outStr
    MultiplySignedInts = outStr
End Function

Public Function WholeProduct(ByRef toks() As String, ByVal n As Long) As String
    Dim i As Long
    Dim total As String
    Dim dbl As Double
    Dim hasDec As Boolean

    If n < 1 Then Exit Function
    For i = 1 To n
        If InStr(toks(i), ".") > 0 Then hasDec = True
    Next i
    total = "1"
    dbl = 1#
    For i = 1 To n
        If hasDec Then
            dbl = dbl * Val(toks(i))
        Else
            total = MultiplySignedInts(total, toks(i))
        End If
    Next i
    If hasDec Then
        WholeProduct = CStr(dbl)
    Else
        WholeProduct = total
    End If
End Function

Public Function WholeArithmeticLine(ByRef toks() As String, ByVal n As Long, ByRef productLine As String) As String
    Dim i As Long
    Dim sumExpr As String
    Dim prodExpr As String
    Dim term As String
    Dim pterm As String
    Dim total As String

    productLine = ""
    If n < 1 Then Exit Function
    total = WholeSum(toks, n)
    If n = 1 Then
        WholeArithmeticLine = "total = " & total
        Exit Function
    End If
    For i = 1 To n
        If i <= 8 Then
            term = toks(i)
            pterm = term
            If Left$(term, 1) = "+" Or Left$(term, 1) = "-" Then pterm = "(" & term & ")"
            If i = 1 Then
                sumExpr = term
                prodExpr = pterm
            Else
                If Left$(term, 1) = "-" Then
                    sumExpr = sumExpr & " - " & Mid$(term, 2)
                Else
                    If Left$(term, 1) = "+" Then term = Mid$(term, 2)
                    sumExpr = sumExpr & " + " & term
                End If
                prodExpr = prodExpr & " * " & pterm
            End If
        ElseIf i = 9 Then
            sumExpr = sumExpr & " + ..."
            prodExpr = prodExpr & " * ..."
        End If
    Next i
    WholeArithmeticLine = "total " & sumExpr & " = " & total
    productLine = "product " & prodExpr & " = " & WholeProduct(toks, n)
End Function

' Facts text for the number line: joined tokens are marked "(joined)".
Public Function JoinedNumberText(ByRef tokTexts() As String, ByRef tokJoined() As Boolean, ByVal tokCount As Long) As String
    Dim i As Long
    Dim outStr As String

    For i = 1 To tokCount
        If i > 1 Then outStr = outStr & " "
        outStr = outStr & tokTexts(i)
        If tokJoined(i) Then outStr = outStr & " (joined)"
    Next i
    JoinedNumberText = outStr
End Function

' Horizontal alignment for cell pos (1-based) of an n-cell joined group.
' Returns "right", "center" or "left": the outer cells lean toward the middle so
' the digits read as one number (1 and 4 -> 14) across the same cells.
Public Function JoinAlignFor(ByVal pos As Long, ByVal n As Long) As String
    If n < 2 Or pos < 1 Or pos > n Then
        JoinAlignFor = "center"
    ElseIf pos = 1 Then
        JoinAlignFor = "right"
    ElseIf pos = n Then
        JoinAlignFor = "left"
    ElseIf n Mod 2 = 1 And pos = (n + 1) \ 2 Then
        JoinAlignFor = "center"
    ElseIf pos <= n \ 2 Then
        JoinAlignFor = "right"
    Else
        JoinAlignFor = "left"
    End If
End Function

Private Sub FlushToken(ByRef run As String, ByRef tokTexts() As String, ByRef tokCount As Long, ByRef cap As Long)
    If Len(run) = 0 Then Exit Sub
    If IsSignedNumberString(run) Then
        AppendToken run, tokTexts, tokCount, cap
    End If
    run = ""
End Sub

Private Sub AppendToken(ByVal tok As String, ByRef tokTexts() As String, ByRef tokCount As Long, ByRef cap As Long)
    tokCount = tokCount + 1
    If tokCount > cap Then
        cap = cap * 2
        ReDim Preserve tokTexts(1 To cap)
    End If
    tokTexts(tokCount) = tok
End Sub

' =============================================================================
' Editable Alphabet Table (sheet "Alphabets", table "AlphabetTable") + Fallback
' Rule: Digit 0 maps to the same letters as 9 (0 is part of 9).
' =============================================================================

Private Function EffectiveLetterRoot(ByVal rootVal As Long) As Long
    Dim r As Long

    r = Abs(rootVal)
    If r = 0 Then
        EffectiveLetterRoot = 9
    ElseIf r > 9 Then
        EffectiveLetterRoot = CLng(DRoot(r))
    Else
        EffectiveLetterRoot = r
    End If
End Function

Private Function TryReadAlphabetsTable(ByRef dataOut As Variant) As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim lastRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Alphabets")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    If ws.ListObjects.Count > 0 Then
        On Error Resume Next
        Set lo = ws.ListObjects("AlphabetTable")
        If lo Is Nothing Then Set lo = ws.ListObjects(1)
        On Error GoTo 0
        If Not lo Is Nothing Then
            If Not lo.DataBodyRange Is Nothing Then
                dataOut = lo.DataBodyRange.Value
                TryReadAlphabetsTable = True
                Exit Function
            End If
        End If
    End If

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow >= 2 Then
        dataOut = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 6)).Value
        TryReadAlphabetsTable = True
    End If
End Function

Public Function AlphabetLettersForRoot(ByVal scriptName As String, ByVal rootVal As Long) As String
    Dim targetRoot As Long
    Dim targetScript As String
    Dim tbl As Variant
    Dim r As Long
    Dim rowScript As String
    Dim rowRoot As Long
    Dim rowLetter As String
    Dim outStr As String

    targetRoot = EffectiveLetterRoot(rootVal)
    targetScript = LCase$(Trim$(scriptName))

    If TryReadAlphabetsTable(tbl) Then
        If IsArray(tbl) Then
            For r = LBound(tbl, 1) To UBound(tbl, 1)
                rowScript = LCase$(Trim$(CStr(tbl(r, 1))))
                If rowScript = targetScript Then
                    If IsNumeric(tbl(r, 4)) Then
                        rowRoot = CLng(tbl(r, 4))
                    ElseIf IsNumeric(tbl(r, 2)) Then
                        rowRoot = CLng(DRoot(CLng(tbl(r, 2))))
                    Else
                        rowRoot = 0
                    End If
                    If rowRoot = targetRoot Then
                        rowLetter = Trim$(CStr(tbl(r, 3)))
                        If Len(rowLetter) > 0 Then
                            If Len(outStr) > 0 Then outStr = outStr & ", "
                            outStr = outStr & rowLetter
                        End If
                    End If
                End If
            Next r
            If Len(outStr) > 0 Then
                AlphabetLettersForRoot = outStr
                Exit Function
            End If
        End If
    End If

    AlphabetLettersForRoot = FallbackLettersForRoot(targetScript, targetRoot)
End Function

Private Function FallbackLettersForRoot(ByVal targetScript As String, ByVal targetRoot As Long) As String
    Dim items() As String
    Dim i As Long
    Dim outStr As String

    Select Case targetScript
        Case "english", "en"
            items = Split("A,B,C,D,E,F,G,H,I,J,K,L,M,N,O,P,Q,R,S,T,U,V,W,X,Y,Z", ",")
        Case "greek", "gr"
            items = Split(ChrW(913) & "," & ChrW(914) & "," & ChrW(915) & "," & ChrW(916) & "," & _
                          ChrW(917) & "," & ChrW(918) & "," & ChrW(919) & "," & ChrW(920) & "," & _
                          ChrW(921) & "," & ChrW(922) & "," & ChrW(923) & "," & ChrW(924) & "," & _
                          ChrW(925) & "," & ChrW(926) & "," & ChrW(927) & "," & ChrW(928) & "," & _
                          ChrW(929) & "," & ChrW(931) & "," & ChrW(932) & "," & ChrW(933) & "," & _
                          ChrW(934) & "," & ChrW(935) & "," & ChrW(936) & "," & ChrW(937), ",")
        Case "hebrew", "he"
            items = Split(ChrW(1488) & "," & ChrW(1489) & "," & ChrW(1490) & "," & ChrW(1491) & "," & _
                          ChrW(1492) & "," & ChrW(1493) & "," & ChrW(1494) & "," & ChrW(1495) & "," & _
                          ChrW(1496) & "," & ChrW(1497) & "," & ChrW(1499) & "," & ChrW(1500) & "," & _
                          ChrW(1502) & "," & ChrW(1504) & "," & ChrW(1505) & "," & ChrW(1506) & "," & _
                          ChrW(1508) & "," & ChrW(1510) & "," & ChrW(1511) & "," & ChrW(1512) & "," & _
                          ChrW(1513) & "," & ChrW(1514), ",")
        Case Else
            Exit Function
    End Select

    For i = LBound(items) To UBound(items)
        If CLng(DRoot(i + 1)) = targetRoot Then
            If Len(outStr) > 0 Then outStr = outStr & ", "
            outStr = outStr & items(i)
        End If
    Next i
    FallbackLettersForRoot = outStr
End Function

Public Function AlphabetLetterAtLevel(ByVal scriptName As String, ByVal digitVal As Long, ByVal levelNum As Long) As String
    Dim groupStr As String
    Dim parts() As String
    Dim idx As Long

    If levelNum < 1 Then Exit Function
    groupStr = AlphabetLettersForRoot(scriptName, digitVal)
    If Len(groupStr) = 0 Then Exit Function
    parts = Split(groupStr, ",")
    idx = levelNum - 1
    If idx >= LBound(parts) And idx <= UBound(parts) Then
        AlphabetLetterAtLevel = Trim$(parts(idx))
    End If
End Function

Public Function WordValue(ByVal textValue As String, Optional ByVal scriptName As String = "Greek", Optional ByVal modeName As String = "ordinal") As Variant
    Dim targetScript As String
    Dim targetMode As String
    Dim tbl As Variant
    Dim useTable As Boolean
    Dim i As Long
    Dim ch As String
    Dim valNum As Long
    Dim total As Long
    Dim matched As Boolean
    Dim r As Long
    Dim rowScript As String
    Dim rowLetter As String

    targetScript = LCase$(Trim$(scriptName))
    targetMode = LCase$(Trim$(modeName))
    If Len(targetScript) = 0 Then targetScript = "greek"
    If Len(targetMode) = 0 Then targetMode = "ordinal"

    useTable = TryReadAlphabetsTable(tbl)
    total = 0

    For i = 1 To Len(textValue)
        ch = Mid$(textValue, i, 1)
        If ch = " " Or ch = "-" Or ch = "'" Then
            GoTo NextChar
        End If
        matched = False
        valNum = 0

        If useTable And IsArray(tbl) Then
            For r = LBound(tbl, 1) To UBound(tbl, 1)
                rowScript = LCase$(Trim$(CStr(tbl(r, 1))))
                If rowScript = targetScript Then
                    rowLetter = Trim$(CStr(tbl(r, 3)))
                    If StrComp(rowLetter, ch, vbTextCompare) = 0 Then
                        If targetMode = "standard" Then
                            If IsNumeric(tbl(r, 5)) Then
                                valNum = CLng(tbl(r, 5))
                            Else
                                valNum = CLng(tbl(r, 2))
                            End If
                        Else
                            valNum = CLng(tbl(r, 2))
                        End If
                        matched = True
                        Exit For
                    End If
                End If
            Next r
        End If

        If Not matched Then
            valNum = FallbackCharValue(targetScript, ch)
            If valNum > 0 Then matched = True
        End If

        If matched Then
            total = total + valNum
        End If
NextChar:
    Next i

    If targetMode = "root" Then
        WordValue = DRoot(total)
    Else
        WordValue = total
    End If
End Function

Private Function FallbackCharValue(ByVal targetScript As String, ByVal ch As String) As Long
    Dim code As Long
    Dim up As String
    Dim arr() As String
    Dim i As Long

    Select Case targetScript
        Case "english", "en"
            up = UCase$(ch)
            code = AscW(up)
            If code >= 65 And code <= 90 Then
                FallbackCharValue = code - 64
            End If
        Case "greek", "gr"
            up = UCase$(ch)
            If AscW(ch) = 962 Then up = ChrW(931)
            arr = Split(ChrW(913) & "," & ChrW(914) & "," & ChrW(915) & "," & ChrW(916) & "," & _
                        ChrW(917) & "," & ChrW(918) & "," & ChrW(919) & "," & ChrW(920) & "," & _
                        ChrW(921) & "," & ChrW(922) & "," & ChrW(923) & "," & ChrW(924) & "," & _
                        ChrW(925) & "," & ChrW(926) & "," & ChrW(927) & "," & ChrW(928) & "," & _
                        ChrW(929) & "," & ChrW(931) & "," & ChrW(932) & "," & ChrW(933) & "," & _
                        ChrW(934) & "," & ChrW(935) & "," & ChrW(936) & "," & ChrW(937), ",")
            For i = LBound(arr) To UBound(arr)
                If arr(i) = up Then
                    FallbackCharValue = i + 1
                    Exit Function
                End If
            Next i
        Case "hebrew", "he"
            arr = Split(ChrW(1488) & "," & ChrW(1489) & "," & ChrW(1490) & "," & ChrW(1491) & "," & _
                        ChrW(1492) & "," & ChrW(1493) & "," & ChrW(1494) & "," & ChrW(1495) & "," & _
                        ChrW(1496) & "," & ChrW(1497) & "," & ChrW(1499) & "," & ChrW(1500) & "," & _
                        ChrW(1502) & "," & ChrW(1504) & "," & ChrW(1505) & "," & ChrW(1506) & "," & _
                        ChrW(1508) & "," & ChrW(1510) & "," & ChrW(1511) & "," & ChrW(1512) & "," & _
                        ChrW(1513) & "," & ChrW(1514), ",")
            For i = LBound(arr) To UBound(arr)
                If arr(i) = ch Then
                    FallbackCharValue = i + 1
                    Exit Function
                End If
            Next i
    End Select
End Function

' =============================================================================
' Model Invariant Checks
' =============================================================================

Public Function CheckDigitOppositeInvariant() As Boolean
    Dim d As Long
    Dim opp As Long

    For d = 0 To 9
        opp = CLng(Opposite(d))
        If d + opp <> 9 Then
            CheckDigitOppositeInvariant = False
            Exit Function
        End If
        If CLng(Opposite(opp)) <> d Then
            CheckDigitOppositeInvariant = False
            Exit Function
        End If
    Next d
    CheckDigitOppositeInvariant = True
End Function

Public Function CheckDoubleReverseInvariant(ByVal textValue As String) As Boolean
    Dim once As String
    Dim twice As String

    once = ReverseDigitString(textValue)
    twice = ReverseDigitString(once)
    CheckDoubleReverseInvariant = (twice = Trim$(textValue))
End Function

Public Function CheckStepBy9Count(ByVal digits As Long) As Boolean
    Dim fam As Variant
    Dim expected As Long
    Dim i As Long

    If digits < 1 Or digits > 3 Then
        CheckStepBy9Count = False
        Exit Function
    End If
    fam = StepBy9Family(1, digits)
    If IsError(fam) Or Not IsArray(fam) Then
        CheckStepBy9Count = False
        Exit Function
    End If
    expected = 1
    For i = 1 To digits
        expected = expected * 10
    Next i
    expected = (expected - 1) \ 9
    CheckStepBy9Count = ((UBound(fam, 2) - LBound(fam, 2) + 1) = expected)
End Function
