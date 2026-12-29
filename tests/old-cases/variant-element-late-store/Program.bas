' Members of the object an element of a Variant's array holds, stored through one name (late binding; VB6
' measured 2026-12-15, probes lb and lb2): V(0).X = 5 for a local, a module's and a record's Variant, nested,
' ByRef, and errors (9 outside, 13 a String that is no number, 13 no array, 91 Nothing). Before 0.0.190 these
' were refused: "V gives no record; it has no members."
Option Explicit
Type Holder
  V As Variant
End Type
Public G As Variant
Sub Bump(P As Variant)
  P(0).X = (P(0).X + 100)
End Sub
Sub Main()
  Console.Show
  On Error Resume Next
  Dim V As Variant
  Dim T As Thing
  Dim R As Holder
  Set T = New Thing
  V = Array(T, New Thing)
  V(0).X = 5
  Console.WriteLine "local " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  G = Array(T)
  G(0).X = 6
  Module1.G(0).X = (Module1.G(0).X + 1)
  Console.WriteLine "module " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  R.V = Array(T)
  R.V(0).X = 8
  Console.WriteLine "record " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  V = Array(Array(1, T))
  V(0)(1).X = 9
  Console.WriteLine "nested " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  V = Array(T)
  Bump V
  Console.WriteLine "byref " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  V(5).X = 1
  Console.WriteLine "outside " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  V(0).X = "12"
  Console.WriteLine "string " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  V(0).X = "x"
  Console.WriteLine "badvalue " & CStr(Err.Number) & " " & CStr(T.X)
  Err.Clear
  Dim E As Variant
  E(0).X = 1
  Console.WriteLine "empty " & CStr(Err.Number)
  Err.Clear
  V = Array(Nothing)
  V(0).X = 1
  Console.WriteLine "nothing " & CStr(Err.Number)
  Err.Clear
  V = Array(T)
  V(0).Inner = Array(1, 2)
  Console.WriteLine "inner " & CStr(Err.Number) & " " & CStr(UBound(T.Inner))
  Err.Clear
  Set V(0).Inner = New Thing
  Console.WriteLine "setinner " & CStr(Err.Number) & " " & TypeName(T.Inner)
  Err.Clear
  V(0).Inner.X = 13
  Console.WriteLine "deeper " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
End Sub
