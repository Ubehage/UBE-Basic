' Linux's version: a function libc.so.6 does not have is error 453 (shown, as 453 is no 8-bit exit code).
Declare Function NoEntry Lib "libc.so.6" () As Long
Sub Main()
  On Error Resume Next
  Dim X As Long
  Dim Number As Long
  X = NoEntry()
  Number = Err.Number
  Console.Show
  Console.WriteLine CStr(Number)
End Sub
