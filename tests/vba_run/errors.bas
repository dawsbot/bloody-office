Attribute VB_Name = "Errors"
' On Error, Resume, Err and error propagation.

Public Function Case_ResumeNextSetsErr() As Variant
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
    Case_ResumeNextSetsErr = Err.Number & "|" & Err.Description & "|" & x
End Function

Public Function Case_ResumeNextContinues() As Variant
    Dim s As String
    On Error Resume Next
    s = "a"
    Err.Raise 5
    s = s & "b"
    Case_ResumeNextContinues = s & Err.Number
End Function

Public Function Case_ResumeNextAssignmentSkipped() As Variant
    Dim x As Long
    x = 7
    On Error Resume Next
    x = CLng("bad")
    Case_ResumeNextAssignmentSkipped = x
End Function

Public Function Case_ErrClear() As Variant
    On Error Resume Next
    Err.Raise 13
    Err.Clear
    Case_ErrClear = Err.Number & "[" & Err.Description & "]"
End Function

Public Function Case_OnErrorGoToZeroClears() As Variant
    On Error Resume Next
    Err.Raise 9
    On Error GoTo 0
    Case_OnErrorGoToZeroClears = Err.Number
End Function

Public Function Case_HandlerReceivesError() As Variant
    On Error GoTo Handler
    Err.Raise 1000, "MySource", "My message"
    Case_HandlerReceivesError = "not reached"
    Exit Function
Handler:
    Case_HandlerReceivesError = Err.Number & "|" & Err.Source & "|" & Err.Description
End Function

Public Function Case_RaiseDefaultDescription() As Variant
    On Error GoTo Handler
    Err.Raise 11
    Exit Function
Handler:
    Case_RaiseDefaultDescription = Err.Description & "|" & Err.Source
End Function

Public Function Case_RaiseUserDefault() As Variant
    On Error GoTo Handler
    Err.Raise 600
    Exit Function
Handler:
    Case_RaiseUserDefault = Err.Description
End Function

Public Function Case_RaiseObjectError() As Variant
    On Error GoTo Handler
    Err.Raise vbObjectError + 513, , "custom"
    Exit Function
Handler:
    Case_RaiseObjectError = Err.Number & "|" & (Err.Number - vbObjectError)
End Function

Public Function Case_ResumeRetries() As Variant
    Dim tries As Long, d As Long
    On Error GoTo Handler
    tries = 0
    Case_ResumeRetries = 10 / d
    Case_ResumeRetries = Case_ResumeRetries & "|" & tries
    Exit Function
Handler:
    tries = tries + 1
    d = 5
    Resume
End Function

Public Function Case_ResumeNextFromHandler() As Variant
    Dim s As String
    On Error GoTo Handler
    s = "a"
    Err.Raise 5
    s = s & "c"
    Case_ResumeNextFromHandler = s
    Exit Function
Handler:
    s = s & "b"
    Resume Next
End Function

Public Function Case_ResumeLabel() As Variant
    Dim s As String
    On Error GoTo Handler
    Err.Raise 5
    s = "skipped"
Continue:
    Case_ResumeLabel = s & "continued"
    Exit Function
Handler:
    s = "handled-"
    Resume Continue
End Function

Public Function Case_ResumeClearsErr() As Variant
    Dim n As Long
    On Error GoTo Handler
    Err.Raise 5
    Case_ResumeClearsErr = "after:" & Err.Number & n
    Exit Function
Handler:
    n = Err.Number
    Resume Next
End Function

Private Sub Thrower()
    Err.Raise 700, "Thrower", "from sub"
End Sub

Private Sub Middle()
    Thrower
    Dim never As Long
    never = 1
End Sub

Public Function Case_PropagatesToCaller() As Variant
    On Error GoTo Handler
    Middle
    Case_PropagatesToCaller = "no error"
    Exit Function
Handler:
    Case_PropagatesToCaller = Err.Number & "|" & Err.Description
End Function

Public Function Case_PropagatesResumeNext() As Variant
    Dim s As String
    On Error Resume Next
    Middle
    s = "after:" & Err.Number
    Case_PropagatesResumeNext = s
End Function

Private Function Guarded() As String
    On Error Resume Next
    Err.Raise 5
    Guarded = "guarded:" & Err.Number
End Function

Public Function Case_CalleeHandlesOwn() As Variant
    Dim r As String
    r = Guarded()
    Case_CalleeHandlesOwn = r & "|" & Err.Number
End Function

Private Function HandlerInCallee() As String
    On Error GoTo H
    Err.Raise 6
    Exit Function
H:
    HandlerInCallee = "callee:" & Err.Number
End Function

Public Function Case_ErrAfterCalleeHandler() As Variant
    Case_ErrAfterCalleeHandler = HandlerInCallee() & "|" & Err.Number
End Function

Public Function Case_ErrorInsideHandler() As Variant
    On Error GoTo Outer
    Case_ErrorInsideHandler = Inner()
    Exit Function
Outer:
    Case_ErrorInsideHandler = "outer:" & Err.Number
End Function

Private Function Inner() As String
    On Error GoTo H
    Err.Raise 1
    Exit Function
H:
    Err.Raise 2
End Function

Public Function Case_ErrorInHandlerUnhandled() As Variant
    On Error GoTo H
    Err.Raise 5
    Exit Function
H:
    Err.Raise 9
End Function

Public Function Case_OnErrorMinusOne() As Variant
    Dim s As String
    On Error GoTo H1
    Err.Raise 1
    Exit Function
H1:
    s = "h1:" & Err.Number
    On Error GoTo -1
    On Error GoTo H2
    Err.Raise 2
    Exit Function
H2:
    Case_OnErrorMinusOne = s & " h2:" & Err.Number
End Function

Public Function Case_SecondErrorWithoutReset() As Variant
    On Error GoTo H
    Err.Raise 1
    Exit Function
H:
    On Error GoTo H2
    Err.Raise 2
    Exit Function
H2:
    Case_SecondErrorWithoutReset = "h2"
End Function

Public Function Case_ResumeWithoutError() As Variant
    Resume Next
End Function

Public Function Case_ErrNumberAssign() As Variant
    Err.Number = 13
    Case_ErrNumberAssign = Err.Number & "|" & Err.Description
    Err.Clear
End Function

Public Function Case_ErrDefaultProperty() As Variant
    On Error Resume Next
    Err.Raise 53
    Case_ErrDefaultProperty = Err
End Function

Public Function Case_ErrorFunction() As Variant
    Case_ErrorFunction = Error(11) & "|" & Error(9999) & "|" & Error(0)
End Function

Public Function Case_ErrorStatement() As Variant
    On Error Resume Next
    Error 57
    Case_ErrorStatement = Err.Number & "|" & Err.Description
End Function

Public Function Case_UnhandledType() As Variant
    Case_UnhandledType = "a" * 2
End Function

Public Function Case_UnhandledOverflow() As Variant
    Dim b As Byte
    b = 255
    b = b + 1
    Case_UnhandledOverflow = b
End Function

Public Function Case_UnhandledSubscript() As Variant
    Dim a(1 To 2) As Long
    Case_UnhandledSubscript = a(3)
End Function

Public Function Case_UnhandledObject() As Variant
    Dim o As Object
    Case_UnhandledObject = o.Name
End Function

Public Function Case_UnhandledNull() As Variant
    Dim s As String
    s = Null
    Case_UnhandledNull = s
End Function

Public Function Case_UnhandledRaiseFromSub() As Variant
    Middle
End Function

Public Function Case_ErrRaiseZero() As Variant
    Err.Raise 0
End Function

Public Function Case_ErrRaiseNegative() As Variant
    On Error Resume Next
    Err.Raise -1
    Case_ErrRaiseNegative = Err.Number
End Function

Public Function Case_ErrRaiseTooBig() As Variant
    Err.Raise 70000
End Function

Public Function Case_ErrRaiseString() As Variant
    On Error Resume Next
    Err.Raise "12"
    Case_ErrRaiseString = Err.Number
End Function

Public Function Case_ErrRaiseNamed() As Variant
    On Error Resume Next
    Err.Raise Number:=1234, Description:="named"
    Case_ErrRaiseNamed = Err.Number & Err.Description
End Function

Public Function Case_ErrSourceDefault() As Variant
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
    Case_ErrSourceDefault = Err.Source
End Function

Public Function Case_HandlerLoop() As Variant
    Dim i As Long, s As String
    On Error GoTo H
    For i = 1 To 3
        If i = 2 Then Err.Raise 5
        s = s & i
Back:
    Next
    Case_HandlerLoop = s
    Exit Function
H:
    s = s & "e"
    Resume Back
End Function

Public Function Case_ResumeNextInLoop() As Variant
    Dim i As Long, s As String, v As Variant
    On Error Resume Next
    For Each v In Array(1, 0, 2)
        s = s & (10 \ v) & ","
    Next
    Case_ResumeNextInLoop = s
End Function

Public Function Case_ResumeNextInIf() As Variant
    Dim s As String
    On Error Resume Next
    If 1 / 0 > 0 Then
        s = "then"
    Else
        s = "else"
    End If
    Case_ResumeNextInIf = s & "|done"
End Function

Public Function Case_ErrLineZero() As Variant
    On Error Resume Next
    Err.Raise 5
    Case_ErrLineZero = Erl
End Function

Public Function Case_ErlNumbered() As Variant
    On Error GoTo H
10  Dim x As Long
20  x = 1 / 0
30  Exit Function
H:
    Case_ErlNumbered = Erl
End Function

Public Function Case_ErrObjectType() As Variant
    Case_ErrObjectType = TypeName(Err)
End Function

Public Function Case_IsErrorCVErr() As Variant
    Dim v As Variant
    v = CVErr(2007)
    Case_IsErrorCVErr = IsError(v) & VarType(v) & CStr(v)
End Function

Public Function Case_CVErrArithmetic() As Variant
    Dim v As Variant
    v = CVErr(5)
    Case_CVErrArithmetic = v + 1
End Function

Public Function Case_CVErrCompare() As Variant
    Case_CVErrCompare = CVErr(5) = CVErr(5)
End Function

Public Function Case_HandlerExitWithErr() As Variant
    Case_HandlerExitWithErr = LeavesErr() & "|" & Err.Number
End Function

Private Function LeavesErr() As String
    On Error GoTo H
    Err.Raise 77
    Exit Function
H:
    LeavesErr = "handled"
End Function

Public Function Case_ErrClearedOnExitFunction() As Variant
    On Error Resume Next
    Err.Raise 9
    Case_ErrClearedOnExitFunction = Err.Number & "|" & ReturnsNothing() & "|" & Err.Number
End Function

Private Function ReturnsNothing() As String
    ReturnsNothing = "x"
End Function

Public Function Case_HandlerDisabledAfterExit() As Variant
    Dim s As String
    On Error Resume Next
    s = HandlerThenRaise()
    Case_HandlerDisabledAfterExit = s & Err.Number
End Function

Private Function HandlerThenRaise() As String
    On Error GoTo H
    Err.Raise 1
    HandlerThenRaise = "x"
    Exit Function
H:
    HandlerThenRaise = "in handler;"
    Err.Raise 3
End Function

Public Function Case_ErlVariableDivision() As Variant
    Dim x As Long, z As Long
    On Error GoTo H
10  x = 1
20  x = x / z
30  Exit Function
H:
    Case_ErlVariableDivision = Erl
End Function

Public Function Case_ErlInCallee() As Variant
    On Error GoTo H
10  NumberedThrower
20  Exit Function
H:
    Case_ErlInCallee = Erl
End Function

Private Sub NumberedThrower()
100 Err.Raise 5
End Sub
