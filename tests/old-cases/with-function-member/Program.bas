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
Function MakeN(ByVal V As Long) As TN
  MakeN.A.L = V
End Function
Function Main() As Long
  With MakeN(8).A
    Main = .L + 34
  End With
End Function
