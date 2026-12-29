' Members of the object an element of a Variant's array holds, stored and read through more than one name
' (late binding; VB6 measured 2026-12-15, probe shapes): V(0).Inner.X = 10 and the like, through every kind of
' Variant element. Before 0.0.190 most were refused ("V gives no record"), and A(0).Inner.X = 11 (an array of
' Variants) made the compiler fail with an internal error.
Option Explicit
Type Holder
  V As Variant
End Type
Public G As Variant
Dim Kept As Thing
Function Give() As Variant
  Give = Array(Kept)
End Function
Sub Bump(P As Variant)
  P(0).Inner.X = (P(0).Inner.X + 100)
End Sub
Sub Fresh(T As Thing)
  Set T = New Thing
  Set T.Inner = New Thing
  Set Kept = T
End Sub
Sub Main()
  Console.Show
  On Error Resume Next
  Dim T As Thing
  Dim R As Holder
  Dim H(2) As Holder
  Dim B(1) As Thing
  Dim V As Variant
  Dim A(1) As Variant
  Fresh T
  R.V = Array(T)
  R.V(0).Inner.X = 1
  Console.WriteLine "record " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "record read " & CStr(R.V(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  G = Array(T)
  Module1.G(0).Inner.X = 2
  Console.WriteLine "module " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "module read " & CStr(Module1.G(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  G = Array(T)
  G(0).Inner.X = 2
  Console.WriteLine "modplain " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "modplain read " & CStr(G(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  V = Array(Array(T))
  V(0)(0).Inner.X = 3
  Console.WriteLine "nested " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "nested read " & CStr(V(0)(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  V = Empty
  Give()(0).Inner.X = 4
  Console.WriteLine "function " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "function read " & CStr(Give()(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  V = Array(T)
  Bump V
  Console.WriteLine "byref " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "byref read " & CStr(T.Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  T.Inner.Inner = Array(T)
  T.Inner.Inner(0).Inner.X = 5
  Console.WriteLine "field " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "field read " & CStr(T.Inner.Inner(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  H(1).V = Array(T)
  H(1).V(0).Inner.X = 6
  Console.WriteLine "records " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "records read " & CStr(H(1).V(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  Set B(0) = T
  B(0).Inner.X = 7
  Console.WriteLine "typed " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "typed read " & CStr(B(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  A(1) = Array(T)
  A(1)(0).Inner.X = 8
  Console.WriteLine "arraynest " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "arraynest read " & CStr(A(1)(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  Set A(0) = T: Set A(0).Inner.Inner = New Thing
  A(0).Inner.Inner.X = 9
  Console.WriteLine "three " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "three read " & CStr(A(0).Inner.Inner.X) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  V = Array(T): Set T.Inner.Inner = New Thing
  V(0).Inner.Inner.X = 10
  Console.WriteLine "threev " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "threev read " & CStr(V(0).Inner.Inner.Twice()) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  V = Array(T)
  Set V(0).Inner.Inner = Nothing
  Console.WriteLine "setchain " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "setchain read " & CStr(TypeName(T.Inner.Inner)) & " " & CStr(Err.Number)
  Err.Clear
  Fresh T
  Set A(0) = T
  A(0).Inner.X = 11
  Console.WriteLine "arraychain " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  Console.WriteLine "arraychain read " & CStr(A(0).Inner.X) & " " & CStr(Err.Number)
  Err.Clear
End Sub
