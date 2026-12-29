' With on an element of the array a Variant holds, in every shape (0.0.191). VB6 empties the element when the
' With starts; UBE keeps it (owner's decision, 2026-12-15), so TypeName gives Thing where VB6 gives Empty. The
' rest is VB6's output (measured 2026-12-15).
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
  With P(0)
    .X = (.X + 100)
  End With
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  Dim T As Thing
  Dim R As Holder
  Dim H(2) As Holder
  Dim V As Variant
  Dim A(1) As Variant
  Set T = New Thing
  Set T.Inner = New Thing
  Set Kept = T
  V = Array(T)
  With V(0)
    .Inner.X = 1
    .X = (.X + 1)
  End With
  Console.WriteLine "plain " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(V(0)) & " " & CStr(T.X)
  Err.Clear
  R.V = Array(T)
  With R.V(0)
    .Inner.X = 2
  End With
  Console.WriteLine "record " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(R.V(0))
  Err.Clear
  G = Array(T)
  With Module1.G(0)
    .Inner.X = 3
  End With
  Console.WriteLine "module " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(G(0))
  Err.Clear
  V = Array(Array(T))
  With V(0)(0)
    .Inner.X = 4
  End With
  Console.WriteLine "nested " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(V(0)(0)) & " " & TypeName(V(0))
  Err.Clear
  With Give()(0)
    .Inner.X = 5
  End With
  Console.WriteLine "function " & CStr(Err.Number) & " " & CStr(T.Inner.X)
  Err.Clear
  H(1).V = Array(T)
  With H(1).V(0)
    .Inner.X = 6
  End With
  Console.WriteLine "records " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(H(1).V(0))
  Err.Clear
  A(1) = Array(T)
  With A(1)(0)
    .Inner.X = 7
  End With
  Console.WriteLine "arraynest " & CStr(Err.Number) & " " & CStr(T.Inner.X) & " " & TypeName(A(1)(0))
  Err.Clear
  V = Array(T)
  Bump V
  Console.WriteLine "byref " & CStr(Err.Number) & " " & CStr(T.X) & " " & TypeName(V(0))
  Err.Clear
  V = Array(T)
  With V(0)
    With .Inner
      .X = 8
    End With
    Set .Inner = Nothing
    .X = .Twice()
  End With
  Console.WriteLine "inner " & CStr(Err.Number) & " " & TypeName(T.Inner) & " " & CStr(T.X) & " " & TypeName(V(0))
  Err.Clear
  V = Array(T)
  With V(0)
    Console.WriteLine "inside " & TypeName(V(0)) & " " & CStr(.X)
  End With
  G = Array(T)
  With G(0)
    ChangeG
    .X = 9
  End With
  Console.WriteLine "changed " & CStr(Err.Number) & " " & CStr(T.X) & " " & TypeName(G)
  Err.Clear
  V = Array(7)
  With V(0)
    .X = 1
  End With
  Console.WriteLine "number " & CStr(Err.Number) & " " & TypeName(V(0)) & " " & CStr(V(0))
  Err.Clear
  V = Array(Nothing)
  With V(0)
    .X = 1
  End With
  Console.WriteLine "nothing " & CStr(Err.Number) & " " & TypeName(V(0))
  Err.Clear
  V = Array(T)
  With V(0)
    .Nope = 1
  End With
  Console.WriteLine "nomember " & CStr(Err.Number) & " " & TypeName(V(0))
  Err.Clear
  V = Array(T)
  Set T = Nothing
  Set Kept = Nothing
  With V(0)
    .X = 10
    Console.WriteLine "only " & CStr(Err.Number) & " " & CStr(.X) & " " & TypeName(V(0))
  End With
End Sub

Sub ChangeG()
  G = 5
End Sub
