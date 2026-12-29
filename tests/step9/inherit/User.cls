VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "User"
Attribute VB_Creatable = True
Option Explicit
Public WithEvents L As TLeaf
Public WithEvents B As TBase
Public Out As String
Private Sub L_Changed(ByVal What As String, Cancel As Boolean)
    Out = Out & "L_Changed " & What & ";"
    If What = "no" Then Cancel = True
End Sub
Private Sub L_Extra(ByVal n As Long)
    Out = Out & "L_Extra " & n & ";"
End Sub
Private Sub B_Done()
    Out = Out & "B_Done;"
End Sub
