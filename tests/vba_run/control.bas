Attribute VB_Name = "Control"
' For, For Each, Do, While, Select Case, GoTo, GoSub and Exit.

Public Function Case_ForBasic() As Variant
    Dim i As Long, s As String
    For i = 1 To 5: s = s & i: Next
    Case_ForBasic = s & "|" & i
End Function

Public Function Case_ForStep() As Variant
    Dim i As Long, s As String
    For i = 1 To 10 Step 3: s = s & i & ",": Next
    Case_ForStep = s & i
End Function

Public Function Case_ForNegativeStep() As Variant
    Dim i As Integer, s As String
    For i = 5 To 1 Step -2: s = s & i: Next
    Case_ForNegativeStep = s & "|" & i
End Function

Public Function Case_ForNeverRuns() As Variant
    Dim i As Long, n As Long
    For i = 5 To 1: n = n + 1: Next
    Case_ForNeverRuns = n & "|" & i
End Function

Public Function Case_ForFloatStep() As Variant
    Dim x As Double, n As Long
    For x = 0 To 1 Step 0.1: n = n + 1: Next
    Case_ForFloatStep = n & "|" & x
End Function

Public Function Case_ForSingleStep() As Variant
    Dim x As Single, n As Long
    For x = 0 To 1 Step 0.1: n = n + 1: Next
    Case_ForSingleStep = n & "|" & x
End Function

Public Function Case_ForStepZero() As Variant
    Dim i As Long, n As Long
    For i = 1 To 3 Step 0
        n = n + 1
        If n >= 5 Then Exit For
    Next
    Case_ForStepZero = n & "|" & i
End Function

Public Function Case_ForModifyCounter() As Variant
    Dim i As Long, s As String
    For i = 1 To 10
        s = s & i
        i = i + 2
    Next
    Case_ForModifyCounter = s & "|" & i
End Function

Public Function Case_ForLimitEvaluatedOnce() As Variant
    Dim i As Long, n As Long, limit As Long
    limit = 3
    For i = 1 To limit
        limit = 10
        n = n + 1
    Next
    Case_ForLimitEvaluatedOnce = n
End Function

Public Function Case_ForExit() As Variant
    Dim i As Long
    For i = 1 To 100
        If i * i > 50 Then Exit For
    Next
    Case_ForExit = i
End Function

Public Function Case_ForNested() As Variant
    Dim i As Long, j As Long, s As String
    For i = 1 To 3
        For j = i To 3
            s = s & i & j & " "
        Next j
    Next i
    Case_ForNested = s
End Function

Public Function Case_ForVariantCounter() As Variant
    Dim v As Variant, s As String
    For v = 1 To 2.5 Step 0.5: s = s & v & ";": Next
    Case_ForVariantCounter = s & TypeName(v)
End Function

Public Function Case_ForVariantTypes() As Variant
    Dim v As Variant
    For v = CByte(1) To 300 Step 100: Next
    Case_ForVariantTypes = TypeName(v) & v
End Function

Public Function Case_ForIntegerOverflow() As Variant
    Dim i As Integer, n As Long
    For i = 32760 To 32767: n = n + 1: Next
    Case_ForIntegerOverflow = n
End Function

Public Function Case_ForByteDown() As Variant
    Dim b As Byte, n As Long
    For b = 3 To 0 Step -1: n = n + 1: Next
    Case_ForByteDown = n
End Function

Public Function Case_ForStringBounds() As Variant
    Dim i As Long, s As String
    For i = "2" To "4": s = s & i: Next
    Case_ForStringBounds = s
End Function

Public Function Case_ForEachArray() As Variant
    Dim v As Variant, s As String
    For Each v In Array(3, "x", 1.5)
        s = s & TypeName(v) & v & ";"
    Next
    Case_ForEachArray = s
End Function

Public Function Case_ForEachModifyArrayElement() As Variant
    Dim a As Variant, v As Variant
    a = Array(1, 2, 3)
    For Each v In a
        v = v * 10
    Next
    Case_ForEachModifyArrayElement = Join(a, ",")
End Function

Public Function Case_ForEachMultiDim() As Variant
    Dim a(1 To 2, 1 To 3) As Long, v As Variant, s As String, i As Long, j As Long
    For i = 1 To 2: For j = 1 To 3: a(i, j) = i * 10 + j: Next: Next
    For Each v In a
        s = s & v & " "
    Next
    Case_ForEachMultiDim = s
End Function

Public Function Case_ForEachCollection() As Variant
    Dim c As New Collection, v As Variant, s As String
    c.Add "a": c.Add "b": c.Add "c"
    For Each v In c
        s = s & v
    Next
    Case_ForEachCollection = s
End Function

Public Function Case_ForEachEmptyCollection() As Variant
    Dim c As New Collection, v As Variant, n As Long
    For Each v In c
        n = n + 1
    Next
    Case_ForEachEmptyCollection = n & TypeName(v)
End Function

Public Function Case_ForEachAfterLoop() As Variant
    Dim v As Variant
    For Each v In Array(1, 2)
    Next
    Case_ForEachAfterLoop = IsEmpty(v)
End Function

Public Function Case_ForEachExit() As Variant
    Dim v As Variant
    For Each v In Array(1, 2, 3)
        If v = 2 Then Exit For
    Next
    Case_ForEachExit = v
End Function

Public Function Case_ForEachNotArray() As Variant
    Dim v As Variant, x As Variant
    x = 5
    For Each v In x
    Next
    Case_ForEachNotArray = "done"
End Function

Public Function Case_ForEachNestedArrays() As Variant
    Dim v As Variant, w As Variant, s As String
    For Each v In Array(Array(1, 2), Array(3))
        For Each w In v
            s = s & w
        Next
        s = s & "/"
    Next
    Case_ForEachNestedArrays = s
End Function

Public Function Case_DoWhile() As Variant
    Dim n As Long
    Do While n < 5: n = n + 2: Loop
    Case_DoWhile = n
End Function

Public Function Case_DoUntil() As Variant
    Dim n As Long
    Do Until n >= 5: n = n + 2: Loop
    Case_DoUntil = n
End Function

Public Function Case_DoLoopWhile() As Variant
    Dim n As Long
    Do: n = n + 1: Loop While n < 0
    Case_DoLoopWhile = n
End Function

Public Function Case_DoLoopUntil() As Variant
    Dim n As Long
    Do
        n = n + 3
    Loop Until n > 10
    Case_DoLoopUntil = n
End Function

Public Function Case_DoExit() As Variant
    Dim n As Long
    Do
        n = n + 1
        If n = 7 Then Exit Do
    Loop
    Case_DoExit = n
End Function

Public Function Case_DoNullCondition() As Variant
    Dim n As Long, v As Variant
    v = Null
    Do While v
        n = n + 1
    Loop
    Case_DoNullCondition = n
End Function

Public Function Case_DoStringCondition() As Variant
    Dim n As Long, v As Variant
    v = "True"
    Do While v
        n = n + 1
        If n > 2 Then v = "0"
    Loop
    Case_DoStringCondition = n
End Function

Public Function Case_DoNested() As Variant
    Dim i As Long, j As Long, n As Long
    Do While i < 3
        i = i + 1
        j = 0
        Do
            j = j + 1
            n = n + 1
            If j = 2 Then Exit Do
        Loop
    Loop
    Case_DoNested = n
End Function

Public Function Case_WhileWend() As Variant
    Dim n As Long
    While n < 4
        n = n + 1
    Wend
    Case_WhileWend = n
End Function

Public Function Case_IfElseIf() As Variant
    Dim s As String, i As Long
    For i = 1 To 4
        If i = 1 Then
            s = s & "a"
        ElseIf i = 2 Then
            s = s & "b"
        ElseIf i = 3 Then
            s = s & "c"
        Else
            s = s & "d"
        End If
    Next
    Case_IfElseIf = s
End Function

Public Function Case_IfSingleLine() As Variant
    Dim s As String
    If 1 > 2 Then s = "x" Else s = "y": s = s & "z"
    Case_IfSingleLine = s
End Function

Public Function Case_IfSingleLineColon() As Variant
    Dim s As String
    If 1 < 2 Then s = "a": s = s & "b" Else s = "c"
    Case_IfSingleLineColon = s
End Function

Public Function Case_IfNull() As Variant
    If Null Then
        Case_IfNull = "then"
    Else
        Case_IfNull = "else"
    End If
End Function

Public Function Case_IfNotNull() As Variant
    If Not Null Then
        Case_IfNotNull = "then"
    Else
        Case_IfNotNull = "else"
    End If
End Function

Public Function Case_IfStringNumber() As Variant
    If "1" Then Case_IfStringNumber = "yes" Else Case_IfStringNumber = "no"
End Function

Public Function Case_IfBadString() As Variant
    If "abc" Then Case_IfBadString = "yes" Else Case_IfBadString = "no"
End Function

Public Function Case_IfEmpty() As Variant
    Dim v As Variant
    If v Then Case_IfEmpty = "yes" Else Case_IfEmpty = "no"
End Function

Public Function Case_IfNoShortCircuit() As Variant
    Dim n As Long
    If False And Bump(n) Then n = 100
    Case_IfNoShortCircuit = n
End Function

Private Function Bump(n As Long) As Boolean
    n = n + 1
    Bump = True
End Function

Public Function Case_IfBitwiseAnd() As Variant
    If 1 And 2 Then Case_IfBitwiseAnd = "yes" Else Case_IfBitwiseAnd = "no"
End Function

Private Function Classify(v As Variant) As String
    Select Case v
    Case 1, 2
        Classify = "small"
    Case 3 To 5
        Classify = "mid"
    Case Is > 100
        Classify = "huge"
    Case "a" To "m"
        Classify = "early"
    Case Else
        Classify = "other"
    End Select
End Function

Public Function Case_SelectList() As Variant
    Case_SelectList = Classify(2) & Classify(4) & Classify(500) & Classify(50) & Classify("c") & Classify("z")
End Function

Public Function Case_SelectStringNumber() As Variant
    Case_SelectStringNumber = Classify("4")
End Function

Public Function Case_SelectFirstWins() As Variant
    Select Case 5
    Case Is > 1: Case_SelectFirstWins = "first"
    Case 5: Case_SelectFirstWins = "second"
    End Select
End Function

Public Function Case_SelectNoMatch() As Variant
    Case_SelectNoMatch = "none"
    Select Case 9
    Case 1: Case_SelectNoMatch = "one"
    End Select
End Function

Public Function Case_SelectIsOperators() As Variant
    Dim s As String, v As Variant
    For Each v In Array(1, 5, 10)
        Select Case v
        Case Is < 5: s = s & "<"
        Case Is = 5: s = s & "="
        Case Is >= 10: s = s & ">"
        End Select
    Next
    Case_SelectIsOperators = s
End Function

Public Function Case_SelectReversedRange() As Variant
    Select Case 4
    Case 5 To 3: Case_SelectReversedRange = "hit"
    Case Else: Case_SelectReversedRange = "miss"
    End Select
End Function

Public Function Case_SelectNull() As Variant
    Select Case Null
    Case 1: Case_SelectNull = "one"
    Case Else: Case_SelectNull = "else"
    End Select
End Function

Public Function Case_SelectStringCase() As Variant
    Select Case "B"
    Case "a" To "c": Case_SelectStringCase = "lower range"
    Case Else: Case_SelectStringCase = "else"
    End Select
End Function

Public Function Case_SelectTrue() As Variant
    Dim x As Long
    x = 7
    Select Case True
    Case x < 5: Case_SelectTrue = "lt5"
    Case x < 10: Case_SelectTrue = "lt10"
    Case Else: Case_SelectTrue = "big"
    End Select
End Function

Public Function Case_SelectMixedClauses() As Variant
    Select Case 8
    Case 1, 3 To 4, Is > 7: Case_SelectMixedClauses = "hit"
    Case Else: Case_SelectMixedClauses = "miss"
    End Select
End Function

Public Function Case_SelectSubjectOnce() As Variant
    Dim n As Long
    Select Case Counter(n)
    Case 5: Case_SelectSubjectOnce = "five"
    Case 1: Case_SelectSubjectOnce = "one"
    End Select
    Case_SelectSubjectOnce = Case_SelectSubjectOnce & n
End Function

Private Function Counter(n As Long) As Long
    n = n + 1
    Counter = n
End Function

Public Function Case_SelectDouble() As Variant
    Select Case 0.1 + 0.2
    Case 0.3: Case_SelectDouble = "equal"
    Case Else: Case_SelectDouble = "differs"
    End Select
End Function

Public Function Case_GoToForward() As Variant
    Dim s As String
    s = "a"
    GoTo Skip
    s = s & "b"
Skip:
    s = s & "c"
    Case_GoToForward = s
End Function

Public Function Case_GoToLoop() As Variant
    Dim n As Long
Again:
    n = n + 1
    If n < 5 Then GoTo Again
    Case_GoToLoop = n
End Function

Public Function Case_GoToLineNumber() As Variant
    Dim n As Long
    n = 1
    GoTo 20
10  n = n + 10
20  n = n + 100
    Case_GoToLineNumber = n
End Function

Public Function Case_GoSubReturn() As Variant
    Dim s As String
    s = "a"
    GoSub Part
    s = s & "c"
    GoSub Part
    Case_GoSubReturn = s
    Exit Function
Part:
    s = s & "b"
    Return
End Function

Public Function Case_GoSubNested() As Variant
    Dim s As String
    GoSub Outer
    Case_GoSubNested = s
    Exit Function
Outer:
    s = s & "("
    GoSub Inner
    s = s & ")"
    Return
Inner:
    s = s & "x"
    Return
End Function

Public Function Case_ReturnWithoutGoSub() As Variant
    Return
End Function

Public Function Case_OnGoTo() As Variant
    Dim k As Long, s As String
    For k = 1 To 3
        On k GoTo L1, L2, L3
L1:     s = s & "1"
        GoTo Done
L2:     s = s & "2"
        GoTo Done
L3:     s = s & "3"
Done:
    Next
    Case_OnGoTo = s
End Function

Public Function Case_OnGoToOutOfRange() As Variant
    Dim s As String
    On 5 GoTo L1
    s = "fell through"
    Case_OnGoToOutOfRange = s
    Exit Function
L1:
    Case_OnGoToOutOfRange = "jumped"
End Function

Public Function Case_OnGoSub() As Variant
    Dim s As String
    On 2 GoSub A, B
    Case_OnGoSub = s & "end"
    Exit Function
A:  s = s & "A"
    Return
B:  s = s & "B"
    Return
End Function

Public Function Case_ExitFunctionValue() As Variant
    Case_ExitFunctionValue = 1
    Exit Function
    Case_ExitFunctionValue = 2
End Function

Public Function Case_ExitForInsideDo() As Variant
    Dim i As Long, n As Long
    For i = 1 To 3
        Do
            n = n + 1
            Exit For
        Loop
    Next
    Case_ExitForInsideDo = n & "|" & i
End Function

Public Function Case_ExitDoInsideFor() As Variant
    Dim i As Long, n As Long
    Do
        For i = 1 To 5
            n = n + 1
            If i = 2 Then Exit For
        Next
        If n >= 4 Then Exit Do
    Loop
    Case_ExitDoInsideFor = n & "|" & i
End Function

Public Function Case_ExitSubFromHelper() As Variant
    Dim s As String
    Helper s
    Case_ExitSubFromHelper = s
End Function

Private Sub Helper(s As String)
    s = "a"
    Exit Sub
    s = "b"
End Sub

Public Function Case_WithinForReenter() As Variant
    Dim i As Long, total As Long
    For i = 1 To 3
        total = total + SumTo(i)
    Next
    Case_WithinForReenter = total
End Function

Private Function SumTo(n As Long) As Long
    Dim k As Long
    For k = 1 To n: SumTo = SumTo + k: Next
End Function

Public Function Case_LabelAfterStatements() As Variant
    Dim n As Long
    n = 1: GoTo Tail
    n = 2
Tail: n = n * 10
    Case_LabelAfterStatements = n
End Function

Public Function Case_ColonStatements() As Variant
    Dim a As Long, b As Long: a = 1: b = 2: Case_ColonStatements = a + b
End Function

Public Function Case_LineContinuation() As Variant
    Case_LineContinuation = 1 + _
        2 + _
        3
End Function
