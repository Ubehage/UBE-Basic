Option Explicit
Function Str(ByVal N As Long) As String
  Str = "own" & N
End Function
Sub Main()
  Console.Show
  Console.WriteLine Str(5)
  Console.WriteLine CStr(Val(12))
  Console.WriteLine CStr(Val("  -1 2.5e1x"))
  Console.WriteLine CStr(Val(True))
  Console.WriteLine CStr(Val(""))
  Console.WriteLine Strings.Str(7)
End Sub
