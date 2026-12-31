Attribute VB_Name = "PyVbaHarnessCall"
Option Explicit

Public Function PyVbaReady() As Long
    PyVbaReady = 1
End Function

Public Function PyVbaRun0() As String
    Dim resultValue As Variant
    PyVbaResetOutput
    On Error GoTo Caught
    Call DigitBoard.ExpandGrid
    resultValue = Empty
    On Error GoTo 0
    PyVbaRun0 = "{""outcome"":""passed"",""value"":" & _
        PyVbaJsonValue(resultValue) & ",""output"":" & PyVbaOutputJson() & "}"
    Exit Function
Caught:
    Dim errNumber As Long
    Dim errSource As String
    Dim errDescription As String
    Dim errLine As Long
    errNumber = Err.number
    errSource = Err.source
    errDescription = Err.description
    errLine = PyVbaLastErl()
    On Error GoTo 0
    PyVbaRun0 = PyVbaFailureJson(errNumber, errSource, _
        errDescription, errLine)
End Function
