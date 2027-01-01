VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Account"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private mBalance As Currency
Private mOwner As String
Private mNext As Account
Private mLog As Collection
Public Kind As String
Public Items As Variant
Private Secret As Long

Private Sub Class_Initialize()
    Set mLog = New Collection
    Kind = "basic"
End Sub

Public Property Get Balance() As Currency
    Balance = mBalance
End Property

Public Property Let Balance(ByVal v As Currency)
    If v < 0 Then Err.Raise 5, "Account", "negative balance"
    mBalance = v
    mLog.Add "set " & v
End Property

Public Property Get Owner() As String
    Owner = mOwner
End Property

Public Property Let Owner(v As String)
    mOwner = UCase(v)
End Property

Public Property Get NextAccount() As Account
    Set NextAccount = mNext
End Property

Public Property Set NextAccount(v As Account)
    Set mNext = v
End Property

Public Property Get LogCount() As Long
    LogCount = mLog.Count
End Property

Public Property Get Entry(ByVal i As Long) As String
    Entry = mLog(i)
End Property

Public Property Let Entry(ByVal i As Long, v As String)
    mLog.Add v & "@" & i
End Property

Public Sub Deposit(amount As Currency)
    Balance = Balance + amount
End Sub

Public Function Describe() As String
    Describe = mOwner & ":" & mBalance & ":" & Me.Kind
End Function

Public Function Self() As Account
    Set Self = Me
End Function

Private Function Hidden() As Long
    Hidden = 42
End Function

Public Function CallHidden() As Long
    CallHidden = Hidden() + Secret
End Function

Public Property Get Log() As Collection
    Set Log = mLog
End Property
