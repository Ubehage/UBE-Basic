Attribute VB_Name = "Module2"
Option Explicit
Public G As Long
Public B As Byte
Dim H As Long

Public Sub S()
  G = G + 1
End Sub

Function F() As Long
  F = 7
End Function

Function Twice(ByVal V As Long) As Long
  Twice = V * 2
End Function

Sub Inc(V As Long)
  V = V + 1
End Sub

Private Sub P()
End Sub
