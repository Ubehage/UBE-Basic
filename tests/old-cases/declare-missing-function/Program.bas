Declare Function NoEntry Lib "kernel32" () As Long
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = NoEntry()
  Main = Err.Number
End Function
