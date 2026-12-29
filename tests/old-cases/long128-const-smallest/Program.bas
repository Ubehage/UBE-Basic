Attribute VB_Name = "Program"
Option Explicit
Const A = -170141183460469231731687303715884105728
Const P = -(170141183460469231731687303715884105728)
Const Q = A + 1
Sub Main()
  Console.Show
  Console.WriteLine CStr(A) & " " & TypeName(A)
  Console.WriteLine CStr(P) & " " & TypeName(P)
  Console.WriteLine CStr(Q)
End Sub
