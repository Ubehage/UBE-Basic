Attribute VB_Name = "Module1"
Option Explicit
Enum E
  A%
  B$
  C& = 5
End Enum

Sub S()
  Console.WriteLine "s"
End Sub

Sub Main()
  Dim% X
  Console.Show
  X = 3
  S%
  Call S$
  If% X = 3 Then Console.WriteLine "if"
  Console.WriteLine CStr(Len%("abc")) & " " & CStr(Abs%(-2.5)) & " " & TypeName(Abs%(-2.5)) & " " & CStr%(7) & " " & CStr(UBound%(Array(1, 2)))
  Console.WriteLine CStr(Asc%("a")) & " " & CStr(Sqr#(16)) & " " & CStr(A) & CStr(B) & CStr(C&) & " " & TypeName(B)
  GoTo L&
  Console.WriteLine "skipped"
L&:
  Console.WriteLine "label"
End Sub
