Declare Sub NoEntry Lib "kernel32" Alias "NoSuchFunctionAtAll" ()
Function Main() As Long
  On Error Resume Next
  NoEntry
  Main = Err.Number
End Function
