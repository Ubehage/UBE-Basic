Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Function Main() As Long
  Dim B As LongPtr
  B = GetModuleHandleW(0)
  Main = PeekByte(B) * 1000 + PeekByte(B + 1)
End Function
