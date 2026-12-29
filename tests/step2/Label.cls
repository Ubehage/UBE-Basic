VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Label"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' A Property Get and Let as the default member, giving a String.

Private mText As String

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Text = "[" & mText & "]"
End Property

Public Property Let Text(ByVal Value As String)
    mText = Value
End Property

Private Sub Class_Terminate()
    On Error Resume Next
    Err.Raise 77, "Label", "inside terminate"
    Err.HelpContext = 99
    Err.HelpFile = "terminate.hlp"
End Sub
