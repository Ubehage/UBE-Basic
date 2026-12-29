Option Explicit

Sub Main()
  Dim B(1) As Bar
  Dim F(2) As Foo
  Dim L() As Foo
  Dim V As Variant

  Console.Show
  On Error Resume Next
  ReDim L(0)
  Set L(0) = New Foo
  L(0).Count = 7
  'Bar objects into a Foo(): error 13, L kept.
  Set B(0) = New Bar
  B(0).Label = "bar"
  V = B
  L = V
  Console.WriteLine "1 " & Err.Number & " " & UBound(L) & " " & L(0).Count & " " & TypeName(L(0))
  Err.Clear
  'Only Nothing: fits.
  Set B(0) = Nothing
  V = B
  L = V
  Console.WriteLine "2 " & Err.Number & " " & UBound(L) & " " & TypeName(L(0))
  Err.Clear
  'Foo objects and Nothing: fits.
  Set F(1) = New Foo
  F(1).Count = 5
  V = F
  L = V
  Console.WriteLine "3 " & Err.Number & " " & UBound(L) & " " & L(1).Count & " " & TypeName(L(0)) & " " & TypeName(L(2))
  Err.Clear
  'A Bar set into the Foo() a Variant holds (0.0.176): its last element.
  Set V(2) = New Bar
  Console.WriteLine "4 " & Err.Number & " " & TypeName(V(2))
  L = V
  Console.WriteLine "5 " & Err.Number & " " & L(1).Count & " " & TypeName(L(2))
  Err.Clear
End Sub
