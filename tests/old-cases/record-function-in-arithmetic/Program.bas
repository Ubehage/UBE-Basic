Type TA
  B As Byte
  L As Long
End Type
Function Make() As TA
End Function
Sub Main()
  Dim L As Long
  L = Make().L + Make()
End Sub
