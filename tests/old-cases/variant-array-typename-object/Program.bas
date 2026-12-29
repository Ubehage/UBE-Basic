' TypeName and VarType of arrays of objects in Variants: "Object()" and 8201 whatever the class, as VB6
' (measured 2026-12-15, every shape here); an Array() of objects is "Variant()".
Option Explicit
Public Ended As Long
Function Make() As Thing()
  Dim R(1) As Thing
  Make = R
End Function
Sub Show(ByVal Name As String, P As Variant)
  Console.WriteLine Name & " " & TypeName(P) & " " & CStr(VarType(P))
End Sub
Sub Main()
  Console.Show
  Dim A() As Thing
  Dim F(2) As Thing
  Dim O() As Object
  Dim V As Variant
  V = A
  Console.WriteLine "never " & TypeName(V) & " " & CStr(VarType(V))
  ReDim A(2)
  V = A
  Console.WriteLine "redim " & TypeName(V) & " " & CStr(VarType(V))
  Set A(0) = New Thing
  V = A
  Console.WriteLine "filled " & TypeName(V)
  V = F
  Console.WriteLine "fixed " & TypeName(V)
  V = O
  Console.WriteLine "object " & TypeName(V)
  V = Make()
  Console.WriteLine "function " & TypeName(V)
  ReDim V(2) As Thing
  Console.WriteLine "redimas " & TypeName(V)
  Show "byref", A
  Show "fixedref", F
  Console.WriteLine "direct " & TypeName(A) & " " & TypeName(F) & " " & TypeName(O)
  Dim W As Variant
  W = V
  Console.WriteLine "copy " & TypeName(W)
  Erase A
  V = A
  Console.WriteLine "erased " & TypeName(V)
  V = Array(New Thing)
  Console.WriteLine "array " & TypeName(V) & " " & TypeName(V(0))
End Sub
