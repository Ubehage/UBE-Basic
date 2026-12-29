Option Explicit
Declare Function GA Lib "kernel32" Alias "GetTickCount" () As Any
Sub Main()
  Console.Show
  Console.WriteLine CStr(GA())
End Sub
