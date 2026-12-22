' A Null written as Split's delimiter goes to its Variant parameter and is error 94 when it runs, as in VB6, after
' the check of the limit (Split("a b", Null, -2) is error 5).
Option Explicit
Sub Main()
  Dim A() As String
  Console.Show
  On Error Resume Next
  A = Split("a b", Null)
  Console.WriteLine CStr(Err.Number)
  Err.Clear
  A = Split("a b", Null, -2)
  Console.WriteLine CStr(Err.Number)
End Sub
