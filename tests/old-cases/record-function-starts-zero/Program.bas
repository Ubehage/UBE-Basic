Type TA
  B As Byte
  L As Long
End Type
Function Count() As TA
  Count.L = Count.L + 1
End Function
Function Main() As Long
  Main = Count().L + Count().L + Count().L
End Function
