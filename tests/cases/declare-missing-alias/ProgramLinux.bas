' Linux's version: libc.so.6 does not have the Alias either: error 453 (shown, as 453 is no 8-bit exit code).
Declare Sub NoEntry Lib "libc.so.6" Alias "NoSuchFunctionAtAll" ()
Sub Main()
  On Error Resume Next
  Dim Number As Long
  NoEntry
  Number = Err.Number
  Console.Show
  Console.WriteLine CStr(Number)
End Sub
