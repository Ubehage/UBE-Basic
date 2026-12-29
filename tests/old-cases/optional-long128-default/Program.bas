Attribute VB_Name = "Program"
' Optional defaults of type Long128 (and the largest whole numbers below it) keep all their bits: typed and Variant,
' in the procedure's own module, from another module (Mod2.bas) and through a class (Class1.cls), early and late.
' UBE 0.0.288 kept only the low 64 bits of a Long128 default (123456789012345678901234567 became
' -1055827308501316729); the same values given as arguments were right.
Option Explicit
Private Const K As Long128 = 123456789012345678901234567

Private Function Typed(Optional V As Long128 = K) As Long128
  Typed = V
End Function

Private Function Untyped(Optional V = 123456789012345678901234567) As String
  Untyped = VarType(V) & " " & V
End Function

Sub Main()
  Dim C As New Class1
  Dim O As Object
  Console.Show
  Console.WriteLine Typed
  Console.WriteLine Typed(5)
  Console.WriteLine Typed(K)
  Console.WriteLine Untyped
  Console.WriteLine Mod2.Big
  Console.WriteLine Big(, 1)
  Console.WriteLine Mod2.Small
  Console.WriteLine Decimals
  Console.WriteLine Kinds
  Console.WriteLine Wide
  Console.WriteLine C.Big
  Console.WriteLine C.Mixed
  Set O = C
  Console.WriteLine O.Big
  Console.WriteLine O.Mixed()
  Console.WriteLine C.Show
  Console.WriteLine O.Show
End Sub
