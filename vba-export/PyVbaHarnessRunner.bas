Attribute VB_Name = "PyVbaHarnessRunner"
Option Explicit

Private mOutput As Collection
Private mStack As Collection
Private mErlNoted As Boolean
Private mErl As Long
Private mProgressPath As String
Private mCovReady As Boolean
Private mCovModules As Long
Private mCovMaxLine As Long
Private mCov() As Byte

Public Sub PyVbaResetOutput()
    Set mOutput = New Collection
    Set mStack = New Collection
    mErlNoted = False
    mErl = 0
End Sub

Public Sub PyVbaFail(ByVal frameName As String, ByVal atLine As Long, _
        ByVal number As Long, ByVal source As String, _
        ByVal description As String)
    If mStack Is Nothing Then Set mStack = New Collection
    If mStack.count < 64 Then
        mStack.Add frameName & "|" & Trim$(Str$(atLine))
    End If
    If Not mErlNoted Then
        mErlNoted = True
        mErl = atLine
    End If
    If number = 0 Then Exit Sub
    Err.Raise number, source, description
End Sub

Public Function PyVbaLastErl() As Long
    PyVbaLastErl = mErl
End Function

Public Function PyVbaStackJson() As String
    Dim parts As String
    Dim item As Variant
    Dim splitAt As Long
    If mStack Is Nothing Then
        PyVbaStackJson = "[]"
        Exit Function
    End If
    For Each item In mStack
        splitAt = InStrRev(item, "|")
        If Len(parts) > 0 Then parts = parts & ","
        parts = parts & "{""proc"":""" & _
            PyVbaJsonEscape(Left$(item, splitAt - 1)) & _
            """,""line"":" & mid$(item, splitAt + 1) & "}"
    Next item
    PyVbaStackJson = "[" & parts & "]"
End Function

Public Sub PyVbaSetProgressPath(ByVal path As String)
    mProgressPath = path
End Sub

Public Sub PyVbaProgress(ByVal fraction As Variant, _
        Optional ByVal message As String = "")
    If Len(mProgressPath) = 0 Then Exit Sub
    On Error Resume Next
    Dim handle As Integer
    Dim clean As String
    clean = Replace$(Replace$(message, vbCr, " "), vbLf, " ")
    handle = FreeFile
    Open mProgressPath For Append As #handle
    Print #handle, Trim$(Str$(CDbl(fraction))) & "|" & clean
    Close #handle
End Sub

Public Sub PyVbaCovInit(ByVal moduleCount As Long, ByVal maxLine As Long)
    If moduleCount < 1 Or maxLine < 1 Then
        mCovReady = False
        Exit Sub
    End If
    mCovModules = moduleCount
    mCovMaxLine = maxLine
    ReDim mCov(1 To moduleCount, 1 To maxLine)
    mCovReady = True
End Sub

Public Sub PyVbaCovHit(ByVal moduleId As Long, ByVal atLine As Long)
    If Not mCovReady Then Exit Sub
    If moduleId < 1 Or moduleId > mCovModules Then Exit Sub
    If atLine < 1 Or atLine > mCovMaxLine Then Exit Sub
    mCov(moduleId, atLine) = 1
End Sub

Public Function PyVbaCovReportJson() As String
    Dim parts As String
    Dim modulePart As String
    Dim m As Long
    Dim n As Long
    If Not mCovReady Then
        PyVbaCovReportJson = "[]"
        Exit Function
    End If
    For m = 1 To mCovModules
        modulePart = ""
        For n = 1 To mCovMaxLine
            If mCov(m, n) = 1 Then
                If Len(modulePart) > 0 Then modulePart = modulePart & ","
                modulePart = modulePart & Trim$(Str$(n))
            End If
        Next n
        If Len(parts) > 0 Then parts = parts & ","
        parts = parts & "[" & modulePart & "]"
    Next m
    PyVbaCovReportJson = "[" & parts & "]"
End Function

Public Sub PyVbaLog(ByVal message As Variant)
    If mOutput Is Nothing Then Set mOutput = New Collection
    On Error Resume Next
    mOutput.Add CStr(message)
End Sub

Public Function PyVbaOutputJson() As String
    Dim parts As String
    Dim item As Variant
    If mOutput Is Nothing Then
        PyVbaOutputJson = "[]"
        Exit Function
    End If
    For Each item In mOutput
        If Len(parts) > 0 Then parts = parts & ","
        parts = parts & """" & PyVbaJsonEscape(CStr(item)) & """"
    Next item
    PyVbaOutputJson = "[" & parts & "]"
End Function

Public Function PyVbaFailureJson(ByVal number As Long, _
        ByVal source As String, ByVal description As String, _
        ByVal errorLine As Long) As String
    PyVbaFailureJson = "{""outcome"":""vba-error"",""number"":" & _
        Trim$(Str$(number)) & ",""source"":""" & PyVbaJsonEscape(source) & _
        """,""description"":""" & PyVbaJsonEscape(description) & _
        """,""line"":" & Trim$(Str$(errorLine)) & _
        ",""stack"":" & PyVbaStackJson() & _
        ",""output"":" & PyVbaOutputJson() & "}"
End Function

Public Sub PyVbaAssert(ByVal condition As Boolean, _
        Optional ByVal message As String = "")
    If condition Then Exit Sub
    If Len(message) = 0 Then message = "Assertion failed"
    Err.Raise 517, "PyVbaHarness.Assert", message
End Sub

Public Sub PyVbaAssertEqual(ByVal expected As Variant, _
        ByVal actual As Variant, Optional ByVal message As String = "")
    Dim same As Boolean
    On Error Resume Next
    same = (expected = actual)
    If Err.number <> 0 Then same = False
    On Error GoTo 0
    If same Then Exit Sub
    Dim detail As String
    detail = "Expected " & PyVbaJsonValue(expected) & _
        " but got " & PyVbaJsonValue(actual)
    If Len(message) > 0 Then detail = message & ": " & detail
    Err.Raise 517, "PyVbaHarness.Assert", detail
End Sub

Public Function PyVbaJsonValue(ByVal value As Variant) As String
    On Error GoTo Unserializable
    Select Case VarType(value)
        Case vbEmpty, vbNull
            PyVbaJsonValue = "null"
        Case vbBoolean
            If value Then
                PyVbaJsonValue = "true"
            Else
                PyVbaJsonValue = "false"
            End If
        Case vbByte, vbInteger, vbLong, vbLongLong, vbSingle, vbDouble, _
                vbCurrency, vbDecimal
            PyVbaJsonValue = Trim$(Str$(value))
        Case vbDate
            PyVbaJsonValue = """" & Format$(value, "yyyy-mm-dd") & "T" & _
                Format$(value, "hh:nn:ss") & """"
        Case vbString
            PyVbaJsonValue = """" & PyVbaJsonEscape(CStr(value)) & """"
        Case Else
            If IsArray(value) Then
                PyVbaJsonValue = PyVbaArrayJson(value)
            ElseIf IsObject(value) Then
                PyVbaJsonValue = """<object:" & _
                    PyVbaJsonEscape(TypeName(value)) & ">"""
            Else
                PyVbaJsonValue = """<" & _
                    PyVbaJsonEscape(TypeName(value)) & ">"""
            End If
    End Select
    Exit Function
Unserializable:
    PyVbaJsonValue = """<unserializable>"""
End Function

Private Function PyVbaArrayJson(ByVal value As Variant) As String
    Dim dimensions As Long
    Dim parts As String
    Dim rowParts As String
    Dim r As Long
    Dim c As Long
    dimensions = PyVbaArrayDimensions(value)
    If dimensions = 1 Then
        For r = LBound(value, 1) To UBound(value, 1)
            If Len(parts) > 0 Then parts = parts & ","
            parts = parts & PyVbaJsonValue(value(r))
        Next r
        PyVbaArrayJson = "[" & parts & "]"
    ElseIf dimensions = 2 Then
        For r = LBound(value, 1) To UBound(value, 1)
            rowParts = ""
            For c = LBound(value, 2) To UBound(value, 2)
                If Len(rowParts) > 0 Then rowParts = rowParts & ","
                rowParts = rowParts & PyVbaJsonValue(value(r, c))
            Next c
            If Len(parts) > 0 Then parts = parts & ","
            parts = parts & "[" & rowParts & "]"
        Next r
        PyVbaArrayJson = "[" & parts & "]"
    Else
        PyVbaArrayJson = """<array:" & Trim$(Str$(dimensions)) & "d>"""
    End If
End Function

Private Function PyVbaArrayDimensions(ByVal value As Variant) As Long
    Dim probe As Long
    Dim count As Long
    On Error GoTo Done
    For count = 1 To 60
        probe = LBound(value, count)
    Next count
Done:
    PyVbaArrayDimensions = count - 1
End Function

Public Function PyVbaJsonEscape(ByVal text As String) As String
    Dim result As String
    Dim i As Long
    Dim code As Long
    result = Replace$(text, "\", "\\")
    result = Replace$(result, """", "\""")
    result = Replace$(result, vbCrLf, "\n")
    result = Replace$(result, vbCr, "\n")
    result = Replace$(result, vbLf, "\n")
    result = Replace$(result, vbTab, "\t")
    For i = 1 To Len(result)
        code = AscW(mid$(result, i, 1))
        If code >= 0 And code < 32 Then
            result = Left$(result, i - 1) & " " & mid$(result, i + 1)
        End If
    Next i
    PyVbaJsonEscape = result
End Function
