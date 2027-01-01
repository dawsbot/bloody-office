Attribute VB_Name = "Platforms"
Option Explicit
#Const DebugBuild = True
#If Mac And DebugBuild Then
    Private Const PlatformLabel = "Mac"
#ElseIf Win64 Then
    Private Const PlatformLabel = "Windows"
#Else
    Private Const PlatformLabel = "Other"
#End If
Public Function PlatformName() As String
    PlatformName = PlatformLabel
End Function
