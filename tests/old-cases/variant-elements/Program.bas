' Arrays of Variants (0.0.95): fixed (Dim Arr(3) without a type) and dynamic, elements given numbers, Strings,
' other elements, Empty and Null, and a Function's Variant; ReDim Preserve keeps them, Erase frees them.
Option Explicit
Function Make(ByVal N As Long)
  If N > 0 Then Make = "text" & N Else Make = Null
End Function
Sub Main()
  Console.Show
  Dim Arr(3)
  Dim Dyn() As Variant
  Dim K As Long
  Dim V
  Arr(1) = 5
  Arr(2) = "abc"
  Arr(3) = Arr(2)
  Console.WriteLine TypeName(Arr(0)) & TypeName(Arr(1)) & TypeName(Arr(2)) & TypeName(Arr(3))
  ReDim Dyn(2)
  Dyn(1) = 1.5!
  Dyn(2) = Arr(2)
  Console.WriteLine TypeName(Dyn(1)) & TypeName(Dyn(2))
  ReDim Preserve Dyn(5)
  Console.WriteLine TypeName(Dyn(2)) & TypeName(Dyn(5))
  For K = 1 To 2000000
    V = "a string " & K
    Arr(K Mod 4) = V
    Dyn(K Mod 6) = Make(K Mod 3)
  Next K
  Console.WriteLine TypeName(V) & TypeName(Dyn(0)) & TypeName(Dyn(1))
  Erase Dyn
End Sub
