Option Explicit
Sub Main()
  Dim N As Variant
  Dim V As Variant
  Console.Show
  On Error Resume Next
  N = Null
  V = Empty: V = Str$(N)
  Console.WriteLine "V= " & Err.Number & " " & VarType(V): Err.Clear
  Console.WriteLine "IsNull " & IsNull(Str$(N)) & " " & Err.Number: Err.Clear
  Console.WriteLine "Len " & Len(Str$(N)) & " " & Err.Number: Err.Clear
  Console.WriteLine "TypeName " & TypeName(Str$(N)) & " " & Err.Number: Err.Clear
  Console.WriteLine "end"
End Sub
