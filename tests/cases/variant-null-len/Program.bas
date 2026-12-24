Option Explicit
Sub Main()
  Dim V As Variant
  Console.Show
  V = Len(Null)
  Console.WriteLine CStr(VarType(V)) & " " & CStr(IsNull(V))
  V = LenB(Null)
  Console.WriteLine CStr(VarType(V)) & " " & CStr(IsNull(V))
End Sub
