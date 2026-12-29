Function WasError() As Long
  WasError = 42
End Function
Function Main() As Long
  Dim X As Long
  Main = WasError
End Function
