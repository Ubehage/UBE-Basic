Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Function Main() As Long
  On Error Resume Next
  Dim B As LongPtr
  B = GetModuleHandleW(0)
  PokeByte B, 1
  Main = Err * 1000 + PeekByte(B)
End Function
