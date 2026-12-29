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
  Dim X As TA
  With X
    For .L = 1 To 2
    Next
  End With
End Sub
