Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Dim Calls As Long
Function Make(ByVal V As Long) As TA
  Calls = Calls + 1
  Make.L = V
End Function
Sub Main()
  Dim N As TN, L As Long
  With N
    L = .A + 1
  End With
End Sub
