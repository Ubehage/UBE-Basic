Declare Sub NoEntry Lib "kernel32" Alias "#65000" ()
Function Main() As Long
  On Error Resume Next
  NoEntry
  Main = Err.Number
End Function
