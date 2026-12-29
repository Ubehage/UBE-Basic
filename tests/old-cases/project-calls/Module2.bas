Attribute VB_Name = "Module2"
Option Explicit
Public G2 As Long

Public Sub S2(ByVal V As Long)
  G2 = V
End Sub

Function F2(ByVal V As Long) As Long
  F2 = V * 10
End Function

Sub Inc2(V As Long)
  V = V + 1
End Sub
