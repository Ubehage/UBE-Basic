Attribute VB_Name = "Program"
Option Explicit
'Hex$ and Oct$ of Int, Fix, Abs or Round of a typed whole number show the digits of its type, as of the variable.
Sub Main()
  Dim I As Integer, L As Long, F As Boolean, B As Byte, LL As LongLong
  Console.Show
  I = -1: L = -1: F = True: B = 5: LL = -1
  Console.WriteLine "I " & Hex$(Int(I)) & " " & Hex$(Fix(I)) & " " & Hex$(Round(I)) & " " & Hex$(Round(I, 1))
  Console.WriteLine "L " & Hex$(Int(L)) & " " & Hex$(Fix(L)) & " " & Hex$(Round(L))
  Console.WriteLine "F " & Hex$(Int(F)) & " " & Hex$(Fix(F)) & " " & Hex$(Round(F))
  Console.WriteLine "B " & Hex$(Int(B)) & " " & Hex$(Round(B))
  Console.WriteLine "LL " & Hex$(Int(LL)) & " " & Hex$(Round(LL))
  Console.WriteLine "oct " & Oct$(Int(I)) & " " & Oct$(Round(L)) & " " & Oct$(Fix(F))
  I = -32768
  Console.WriteLine "round% " & Hex$(Round(I)) & " " & Hex$(Abs(I))
  L = -2147483647 - 1
  Console.WriteLine "abs& " & Hex$(Abs(L))
  'A calculated value inside counts as a LongLong, as for Hex$(I - 2) (LANGUAGE.md, Hex$; VB6: FFFD).
  I = -1
  Console.WriteLine "calc " & Hex$(Int(I - 2))
End Sub
