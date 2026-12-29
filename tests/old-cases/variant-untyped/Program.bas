' Variants without As (0.0.95): a Dim, a Static, a Function and a parameter without a type are Variants, as in
' VB6, and start Empty. A ByRef Variant parameter is the caller's Variant (the caller sees the change); a ByVal
' one is a copy. A value of any type passed to a Variant parameter becomes a Variant of its own (VarType(I)).
Option Explicit
Function F()
  F = 2.5
End Function
Sub S(X)
  Console.WriteLine "in S: " & TypeName(X)
  X = "changed"
End Sub
Function G(ByVal X As Variant) As Variant
  X = 1
  G = X
End Function
Sub Main()
  Console.Show
  Dim A, B As Long
  Static C
  Dim R
  Dim I As Integer
  Dim Text As String
  Dim Small As Byte
  Console.WriteLine TypeName(A) & " " & TypeName(C) & " " & IsEmpty(R)
  R = F()
  Console.WriteLine TypeName(R)
  A = 7
  S A
  Console.WriteLine TypeName(A)
  R = G(A)
  Console.WriteLine TypeName(A) & " " & TypeName(R)
  I = 3
  Text = "hi"
  Console.WriteLine VarType(I) & " " & VarType(Text) & " " & VarType(Text & "x") & " " & VarType(2.5) & " " & TypeName(I * 1000) & " " & _
    TypeName(1 = 1) & " " & VarType(#1/1/2000#) & " " & TypeName(Small) & " " & TypeName(I + 40000)
  Console.WriteLine IsEmpty(I) & " " & IsNull(Text) & " " & TypeName(B)
End Sub
