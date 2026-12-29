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
Function Main() As Long
  Dim I As Long, V As Long
  For I = 1 To 3
    With Make(I)
      V = .L
    End With
  Next I
  Main = V * 10 + Calls
End Function
