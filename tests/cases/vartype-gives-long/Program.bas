Option Explicit
Sub Main()
  Dim V As Variant
  Console.Show
  Console.WriteLine TypeName(VarType(5))
  V = VarType("a")
  Console.WriteLine TypeName(V) & " " & V
  V = VarType(V)
  Console.WriteLine V
  Console.WriteLine TypeName(VarType(Null)) & " " & VarType(Null)
End Sub
