Attribute VB_Name = "Objects"
' Classes, properties, default members, With, Set, Is, TypeOf,
' Collection and Dictionary.

Public Function Case_ClassInitialize() As Variant
    Dim t As Tracker
    InitCount = 0
    Set t = New Tracker
    Case_ClassInitialize = t.Tag & InitCount
End Function

Public Function Case_AsNewIsLazy() As Variant
    Dim t As New Tracker
    InitCount = 0
    Dim before As Long
    before = InitCount
    Case_AsNewIsLazy = before & "|" & t.Tag & "|" & InitCount
End Function

Public Function Case_AsNewRecreates() As Variant
    Dim t As New Tracker
    InitCount = 0
    t.Tag = "x"
    Set t = Nothing
    Case_AsNewRecreates = (t Is Nothing) & "|" & t.Tag
End Function

Public Function Case_TerminateOnNothing() As Variant
    Dim t As Tracker
    TermLog = ""
    Set t = New Tracker
    t.Tag = "a"
    Set t = Nothing
    Case_TerminateOnNothing = TermLog
End Function

Public Function Case_TerminateOnScopeExit() As Variant
    TermLog = ""
    MakeAndDrop
    Case_TerminateOnScopeExit = TermLog
End Function

Private Sub MakeAndDrop()
    Dim t As New Tracker
    t.Tag = "scoped"
End Sub

Public Function Case_TerminateSharedReference() As Variant
    Dim a As Tracker, b As Tracker
    TermLog = ""
    Set a = New Tracker
    a.Tag = "shared"
    Set b = a
    Set a = Nothing
    Dim mid As String
    mid = TermLog
    Set b = Nothing
    Case_TerminateSharedReference = "[" & mid & "][" & TermLog & "]"
End Function

Public Function Case_TerminateReassign() As Variant
    Dim a As Tracker
    TermLog = ""
    Set a = New Tracker
    a.Tag = "first"
    Set a = New Tracker
    a.Tag = "second"
    Case_TerminateReassign = TermLog
End Function

Public Function Case_TerminateInCollection() As Variant
    Dim c As New Collection, t As Tracker
    TermLog = ""
    Set t = New Tracker
    t.Tag = "kept"
    c.Add t
    Set t = Nothing
    Dim mid As String
    mid = TermLog
    c.Remove 1
    Case_TerminateInCollection = "[" & mid & "][" & TermLog & "]"
End Function

Public Function Case_TerminateTemporary() As Variant
    TermLog = ""
    Dim s As String
    s = New Tracker Is Nothing
    Case_TerminateTemporary = s & "|" & Len(TermLog)
End Function

Public Function Case_TerminateVariant() As Variant
    Dim v As Variant
    TermLog = ""
    Set v = New Tracker
    v.Tag = "var"
    v = 5
    Case_TerminateVariant = TermLog
End Function

Public Function Case_TerminateArray() As Variant
    Dim a(1) As Tracker
    TermLog = ""
    Set a(0) = New Tracker
    a(0).Tag = "el"
    Erase a
    Case_TerminateArray = TermLog
End Function

Public Function Case_PropertyLetGet() As Variant
    Dim a As New Account
    a.Balance = 10.5
    a.Deposit 2
    Case_PropertyLetGet = a.Balance & "|" & TypeName(a.Balance) & "|" & a.LogCount
End Function

Public Function Case_PropertyLetRaises() As Variant
    Dim a As New Account
    On Error Resume Next
    a.Balance = -1
    Case_PropertyLetRaises = Err.Number & "|" & Err.Source & "|" & Err.Description & "|" & a.Balance
End Function

Public Function Case_PropertyLetString() As Variant
    Dim a As New Account
    a.Owner = "ann"
    Case_PropertyLetString = a.Owner & "|" & a.Describe()
End Function

Public Function Case_PropertySet() As Variant
    Dim a As New Account, b As New Account
    b.Owner = "bob"
    Set a.NextAccount = b
    Case_PropertySet = a.NextAccount.Owner & "|" & (a.NextAccount Is b)
End Function

Public Function Case_PropertyGetNothing() As Variant
    Dim a As New Account
    Case_PropertyGetNothing = a.NextAccount Is Nothing
End Function

Public Function Case_PropertyWithArgument() As Variant
    Dim a As New Account
    a.Balance = 1
    a.Entry(7) = "note"
    Case_PropertyWithArgument = a.Entry(2) & "|" & a.LogCount
End Function

Public Function Case_PublicField() As Variant
    Dim a As New Account
    a.Kind = "gold"
    Case_PublicField = a.Kind & "|" & a.Describe()
End Function

Public Function Case_PublicVariantFieldArray() As Variant
    Dim a As New Account
    a.Items = Array(1, 2, 3)
    a.Items(1) = 20
    Case_PublicVariantFieldArray = Join(a.Items, ",")
End Function

Public Function Case_PrivateMethodHidden() As Variant
    Dim a As Object
    Set a = New Account
    Case_PrivateMethodHidden = a.Hidden()
End Function

Public Function Case_PrivateMethodInside() As Variant
    Dim a As New Account
    Case_PrivateMethodInside = a.CallHidden()
End Function

Public Function Case_PrivateFieldHidden() As Variant
    Dim a As Object
    Set a = New Account
    Case_PrivateFieldHidden = a.Secret
End Function

Public Function Case_MeReturnsSelf() As Variant
    Dim a As New Account
    Case_MeReturnsSelf = a.Self() Is a
End Function

Public Function Case_ObjectReturnedCollection() As Variant
    Dim a As New Account
    a.Balance = 3
    a.Log.Add "extra"
    Case_ObjectReturnedCollection = a.Log.Count & "|" & a.Log(2)
End Function

Public Function Case_LateBoundMethod() As Variant
    Dim o As Object
    Set o = New Account
    o.Owner = "late"
    Case_LateBoundMethod = o.Describe & "|" & TypeName(o)
End Function

Public Function Case_MissingMember() As Variant
    Dim o As Object
    Set o = New Account
    Case_MissingMember = o.NoSuchThing
End Function

Public Function Case_DefaultMemberRead() As Variant
    Dim v As New Vector
    v.Add "a": v.Add "b"
    Case_DefaultMemberRead = v(2) & v.Item(1)
End Function

Public Function Case_DefaultMemberLet() As Variant
    Dim c As New Celsius
    c = 21.5
    Case_DefaultMemberLet = c.Value & "|" & (c + 1)
End Function

Public Function Case_DefaultMemberConcat() As Variant
    Dim c As New Celsius
    c.Value = 3
    Case_DefaultMemberConcat = "t=" & c
End Function

Public Function Case_DefaultMemberToVariant() As Variant
    Dim c As New Celsius, v As Variant
    c.Value = 4
    v = c
    Case_DefaultMemberToVariant = TypeName(v) & v
End Function

Public Function Case_DefaultMemberCompare() As Variant
    Dim c As New Celsius
    c.Value = 4
    Case_DefaultMemberCompare = (c = 4) & "|" & (c > 3)
End Function

Public Function Case_NoDefaultMember() As Variant
    Dim a As New Account
    Case_NoDefaultMember = "x" & a
End Function

Public Function Case_ForEachNewEnum() As Variant
    Dim v As New Vector, x As Variant, s As String
    v.Add 1: v.Add 2: v.Add 3
    For Each x In v
        s = s & x
    Next
    Case_ForEachNewEnum = s
End Function

Public Function Case_WithBlock() As Variant
    Dim a As New Account
    With a
        .Owner = "with"
        .Balance = 5
        .Deposit 1
        Case_WithBlock = .Describe() & "|" & .Balance
    End With
End Function

Public Function Case_WithNested() As Variant
    Dim a As New Account, b As New Account
    Set a.NextAccount = b
    With a
        .Owner = "outer"
        With .NextAccount
            .Owner = "inner"
        End With
        Case_WithNested = .Owner & "|" & b.Owner
    End With
End Function

Public Function Case_WithNewObject() As Variant
    With New Account
        .Owner = "temp"
        Case_WithNewObject = .Describe()
    End With
End Function

Public Function Case_WithCollection() As Variant
    Dim c As New Collection
    With c
        .Add 1
        .Add 2
        Case_WithCollection = .Count
    End With
End Function

Public Function Case_WithNothing() As Variant
    Dim a As Account
    With a
        Case_WithNothing = .Owner
    End With
End Function

Public Function Case_WithExitEarly() As Variant
    Dim i As Long, a As New Account
    For i = 1 To 3
        With a
            .Kind = "k" & i
            If i = 2 Then Exit For
        End With
    Next
    Case_WithExitEarly = a.Kind
End Function

Public Function Case_IsSameObject() As Variant
    Dim a As Object, b As Object, c As Object
    Set a = New Collection
    Set b = a
    Set c = New Collection
    Case_IsSameObject = (a Is b) & "|" & (a Is c) & "|" & (a Is Nothing) & "|" & (Nothing Is Nothing)
End Function

Public Function Case_IsNotObject() As Variant
    Dim v As Variant
    v = 5
    Case_IsNotObject = v Is Nothing
End Function

Public Function Case_TypeOfClass() As Variant
    Dim o As Object
    Set o = New Account
    Case_TypeOfClass = (TypeOf o Is Account) & "|" & (TypeOf o Is Tracker) & "|" & (TypeOf o Is Object)
End Function

Public Function Case_TypeOfCollection() As Variant
    Dim o As Object
    Set o = New Collection
    Case_TypeOfCollection = TypeOf o Is Collection
End Function

Public Function Case_TypeOfNothing() As Variant
    Dim o As Object
    Case_TypeOfNothing = TypeOf o Is Collection
End Function

Public Function Case_SetRequired() As Variant
    Dim o As Object
    o = New Collection
End Function

Public Function Case_SetToNonObject() As Variant
    Dim o As Object, v As Variant
    v = 5
    Set o = v
End Function

Public Function Case_SetVariant() As Variant
    Dim v As Variant
    Set v = New Collection
    Case_SetVariant = IsObject(v) & TypeName(v) & VarType(v)
End Function

Public Function Case_LetObjectIntoVariantNoDefault() As Variant
    Dim v As Variant
    v = New Collection
    Case_LetObjectIntoVariantNoDefault = TypeName(v)
End Function

Public Function Case_NothingMember() As Variant
    Dim a As Account
    Case_NothingMember = a.Owner
End Function

Public Function Case_TypedObjectMismatch() As Variant
    Dim a As Account, o As Object
    Set o = New Tracker
    Set a = o
End Function

Public Function Case_ObjectVarType() As Variant
    Dim o As Object
    Case_ObjectVarType = VarType(o) & TypeName(o) & IsObject(o)
End Function

Public Function Case_CollectionBasics() As Variant
    Dim c As New Collection
    c.Add "a", "k1"
    c.Add "b"
    c.Add "c", "k3"
    Case_CollectionBasics = c.Count & c(1) & c("K3") & c.Item(2)
End Function

Public Function Case_CollectionBeforeAfter() As Variant
    Dim c As New Collection, s As String, v As Variant
    c.Add "m"
    c.Add "first", Before:=1
    c.Add "last", After:=2
    c.Add "second", , 2
    For Each v In c: s = s & v & ",": Next
    Case_CollectionBeforeAfter = s
End Function

Public Function Case_CollectionDuplicateKey() As Variant
    Dim c As New Collection
    c.Add 1, "a"
    c.Add 2, "A"
End Function

Public Function Case_CollectionMissingKey() As Variant
    Dim c As New Collection
    c.Add 1, "a"
    Case_CollectionMissingKey = c("zz")
End Function

Public Function Case_CollectionBadIndex() As Variant
    Dim c As New Collection
    c.Add 1
    Case_CollectionBadIndex = c(2)
End Function

Public Function Case_CollectionIndexZero() As Variant
    Dim c As New Collection
    c.Add 1
    Case_CollectionIndexZero = c(0)
End Function

Public Function Case_CollectionRemove() As Variant
    Dim c As New Collection
    c.Add "a", "x": c.Add "b", "y": c.Add "c", "z"
    c.Remove "y"
    c.Remove 1
    Case_CollectionRemove = c.Count & c(1)
End Function

Public Function Case_CollectionRemoveMissing() As Variant
    Dim c As New Collection
    c.Remove 1
End Function

Public Function Case_CollectionNumericKey() As Variant
    Dim c As New Collection
    c.Add "v", CStr(5)
    Case_CollectionNumericKey = c("5")
End Function

Public Function Case_CollectionNonStringKey() As Variant
    Dim c As New Collection
    c.Add "v", 5
    Case_CollectionNonStringKey = c.Count
End Function

Public Function Case_CollectionItemNotAssignable() As Variant
    Dim c As New Collection
    c.Add 1
    c(1) = 2
End Function

Public Function Case_CollectionHoldsCopy() As Variant
    Dim c As New Collection, x As Long
    x = 1
    c.Add x
    x = 2
    Case_CollectionHoldsCopy = c(1)
End Function

Public Function Case_CollectionOfArrays() As Variant
    Dim c As New Collection
    c.Add Array(1, 2)
    Case_CollectionOfArrays = c(1)(1)
End Function

Public Function Case_CollectionObjectsShared() As Variant
    Dim c As New Collection, a As New Account
    c.Add a
    a.Owner = "zed"
    Case_CollectionObjectsShared = c(1).Owner
End Function

Public Function Case_CollectionItemType() As Variant
    Dim c As New Collection
    c.Add CByte(3)
    Case_CollectionItemType = TypeName(c(1))
End Function

Public Function Case_CollectionFloatIndex() As Variant
    Dim c As New Collection
    c.Add "a": c.Add "b": c.Add "c"
    Case_CollectionFloatIndex = c(1.5) & c(2.5)
End Function

Public Function Case_CollectionKeyNumericString() As Variant
    Dim c As New Collection
    c.Add "a": c.Add "b"
    Case_CollectionKeyNumericString = c("2")
End Function

Public Function Case_DictionaryBasics() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    d("b") = 2
    d.Item("c") = 3
    Case_DictionaryBasics = d.Count & d("a") & d.Item("b") & d.Exists("c") & d.Exists("A")
End Function

Public Function Case_DictionaryMissingRead() As Variant
    Dim d As Object, v As Variant
    Set d = CreateObject("Scripting.Dictionary")
    v = d("missing")
    Case_DictionaryMissingRead = d.Count & IsEmpty(v) & d.Exists("missing")
End Function

Public Function Case_DictionaryDuplicate() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    d.Add "a", 2
End Function

Public Function Case_DictionaryKeysItems() As Variant
    Dim d As Object, k As Variant, s As String
    Set d = CreateObject("Scripting.Dictionary")
    d("x") = 10: d("y") = 20
    For Each k In d.Keys: s = s & k: Next
    s = s & "|" & Join(d.Items, ",") & "|" & LBound(d.Keys) & UBound(d.Items)
    Case_DictionaryKeysItems = s
End Function

Public Function Case_DictionaryKeysArray() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(1) = "a": d("1") = "b": d(1.5) = "c"
    Case_DictionaryKeysArray = d.Keys
End Function

Public Function Case_DictionaryNumericKeys() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(1) = "int"
    d(1#) = "dbl"
    d(CLng(1)) = "lng"
    Case_DictionaryNumericKeys = d.Count & d(1)
End Function

Public Function Case_DictionaryRemove() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1: d("b") = 2: d("c") = 3
    d.Remove "b"
    Case_DictionaryRemove = Join(d.Keys, ",") & d.Count
End Function

Public Function Case_DictionaryRemoveMissing() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Remove "zz"
End Function

Public Function Case_DictionaryRemoveAll() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1
    d.RemoveAll
    Case_DictionaryRemoveAll = d.Count
End Function

Public Function Case_DictionaryCompareMode() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("Key") = 1
    d("KEY") = 2
    Case_DictionaryCompareMode = d.Count & d("key") & d.CompareMode
End Function

Public Function Case_DictionaryCompareModeAfterAdd() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1
    d.CompareMode = vbTextCompare
End Function

Public Function Case_DictionaryKeyRename() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("old") = 1
    d.Key("old") = "new"
    Case_DictionaryKeyRename = d.Exists("old") & d("new") & Join(d.Keys, ",")
End Function

Public Function Case_DictionaryItemsCopy() As Variant
    Dim d As Object, it As Variant
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1
    it = d.Items
    it(0) = 99
    Case_DictionaryItemsCopy = d("a")
End Function

Public Function Case_DictionaryObjectItem() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "c", New Collection
    d("c").Add 5
    Case_DictionaryObjectItem = d("c").Count & TypeName(d("c"))
End Function

Public Function Case_DictionaryOrder() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("z") = 1: d("a") = 2: d("m") = 3
    d.Remove "a"
    d("b") = 4
    Case_DictionaryOrder = Join(d.Keys, "")
End Function

Public Function Case_DictionaryEmptyKey() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(Empty) = "e"
    d("") = "s"
    Case_DictionaryEmptyKey = d.Count
End Function

Public Function Case_DictionaryTypeName() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Case_DictionaryTypeName = TypeName(d) & TypeName(d.Keys)
End Function

Public Function Case_DictionaryCountEmpty() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Case_DictionaryCountEmpty = UBound(d.Keys)
End Function

Public Function Case_DictionaryBoolKey() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(True) = "t"
    d(-1) = "m"
    Case_DictionaryBoolKey = d.Count
End Function

Public Function Case_ObjectInArrayByRef() As Variant
    Dim arr(1) As Account
    Set arr(0) = New Account
    arr(0).Owner = "arr"
    Rename arr(0)
    Case_ObjectInArrayByRef = arr(0).Owner
End Function

Private Sub Rename(a As Account)
    a.Owner = "renamed"
End Sub

Public Function Case_ObjectByValStillShared() As Variant
    Dim a As New Account
    RenameByVal a
    Case_ObjectByValStillShared = a.Owner
End Function

Private Sub RenameByVal(ByVal a As Account)
    a.Owner = "byval"
    Set a = Nothing
End Sub

Public Function Case_ObjectByRefReplace() As Variant
    Dim a As New Account
    a.Owner = "orig"
    Replace1 a
    Case_ObjectByRefReplace = a.Owner
End Function

Private Sub Replace1(a As Account)
    Set a = New Account
    a.Owner = "replaced"
End Sub

Public Function Case_FunctionReturnsObject() As Variant
    Case_FunctionReturnsObject = MakeAccount("fn").Owner
End Function

Private Function MakeAccount(name As String) As Account
    Set MakeAccount = New Account
    MakeAccount.Owner = name
End Function

Public Function Case_FunctionReturnsObjectNoSet() As Variant
    Case_FunctionReturnsObjectNoSet = TypeName(BadReturn())
End Function

Private Function BadReturn() As Object
    BadReturn = New Collection
End Function

Public Function Case_CallByNameGet() As Variant
    Dim a As New Account
    a.Owner = "cbn"
    Case_CallByNameGet = CallByName(a, "Owner", VbGet)
End Function

Public Function Case_CallByNameLet() As Variant
    Dim a As New Account
    CallByName a, "Owner", VbLet, "set"
    Case_CallByNameLet = a.Owner
End Function

Public Function Case_CallByNameMethod() As Variant
    Dim a As New Account
    CallByName a, "Deposit", VbMethod, 4
    Case_CallByNameMethod = a.Balance
End Function

Public Function Case_TypeNameNothingTyped() As Variant
    Dim a As Account, c As Collection
    Case_TypeNameNothingTyped = TypeName(a) & TypeName(c)
End Function
