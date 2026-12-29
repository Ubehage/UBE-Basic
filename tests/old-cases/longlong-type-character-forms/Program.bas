Option Explicit
Const C&& = 5
Dim M&&

Function Twice&&(ByVal P&&)
  Twice&& = P&& * 2
End Function

Sub Main()
  Dim A&&, I&&
  Dim L As LongLong
  Console.Show
  A&& = 1099511627776&&
  L&& = A + 1
  M = Twice&&(A)
  For I&& = 1 To 2
  Next I&&
  Console.WriteLine CStr(A&&) & " " & TypeName(A) & " " & CStr(L&&) & " " & CStr(M&&) & " " & CStr(C&&) & " " & TypeName(C) & " " & CStr(I&&) & " " & TypeName(Twice(1))
End Sub
