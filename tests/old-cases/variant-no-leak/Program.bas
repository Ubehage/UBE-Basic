' Variants give back their Strings (0.0.95): a Variant given a new String, a Number over a String, an
' element, a ByVal parameter's copy, a value passed to a Variant parameter and a Function's Variant, millions
' of times, in a job that allows 32 MB.
Option Explicit
Function Make(ByVal N As Long) As Variant
  If ((N Mod 2) = 0) Then Make = "text " & N Else Make = N
End Function
Function Kind(ByVal V As Variant) As Long
  V = "replaced " & VarType(V)
  Kind = Len(TypeName(V))
End Function
Sub Main()
  Console.Show
  Dim V
  Dim W As Variant
  Dim Arr(7)
  Dim K As Long
  Dim Total As Long
  For K = 1 To 3000000
    V = "a string of some length " & K
    W = V
    Arr(K Mod 8) = W
    If ((K Mod 3) = 0) Then V = K
    Total = (Total + Kind(W) + Kind("passed " & K) + VarType(Make(K)))
    W = Empty
  Next K
  If (Total = 0) Then Console.WriteLine "never"
End Sub
