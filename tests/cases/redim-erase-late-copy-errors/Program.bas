Attribute VB_Name = "Program"
' ReDim and Erase of a member reached through an object bound late (a Variant's object, an object As Object, With O,
' an element of an array of Variants, a chain O.K.V) compile, and when the program runs they read the member and
' fail: with VB6's error where VB6 raises one (VB6, measured 2026-12-21: 13 when Erase reads no array, 438 for a
' missing member, 6 for a bound, before the read, 424 for no object, 91 for Nothing), else with error 10, where VB6
' changes only the copy it read and goes on with Err 0 (owner's decision, 2026-12-21: such statements must give a
' run-time error; the number is the agent's decision). The object's member never changes. Before 0.0.290: "V is not
' an array"; an earlier round of 0.0.290 refused them when compiling.
Option Explicit
Sub Main()
  Dim VV As Variant
  Dim O As Object
  Dim H As New Holder
  Dim A(1) As Variant
  Console.Show
  On Error Resume Next
  H.V = Array(1, 2, 3)
  Set VV = H
  ReDim VV.V(5)
  Console.WriteLine "ReDim VV.V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  ReDim Preserve VV.V(5)
  Console.WriteLine "ReDim Preserve VV.V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  Erase VV.V
  Console.WriteLine "Erase VV.V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  Set O = H
  Erase O.V
  Console.WriteLine "Erase O.V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  H.M = 7
  Erase O.M
  Console.WriteLine "Erase O.M " & Err.Number & " " & H.M
  Err.Clear
  Erase O.Nope
  Console.WriteLine "Erase O.Nope " & Err.Number
  Err.Clear
  ReDim VV.Nope(2)
  Console.WriteLine "ReDim VV.Nope " & Err.Number
  Err.Clear
  ReDim VV.M(2)
  Console.WriteLine "ReDim VV.M " & Err.Number & " " & H.M
  Err.Clear
  ReDim VV.PG(3)
  Console.WriteLine "ReDim VV.PG " & Err.Number & " " & H.Gets
  Err.Clear
  Set H.K = New Holder
  H.K.V = Array(1)
  Erase O.K.V
  Console.WriteLine "Erase O.K.V " & Err.Number & " " & UBound(H.K.V)
  Err.Clear
  With O
    Erase .V
  End With
  Console.WriteLine "With O Erase .V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  Set A(1) = H
  ReDim A(1).V(4)
  Console.WriteLine "ReDim A(1).V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  Erase A(1).V
  Console.WriteLine "Erase A(1).V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  ReDim VV.V(1E+30)
  Console.WriteLine "ReDim VV.V(1E+30) " & Err.Number & " " & H.Gets
  Err.Clear
  VV = 5
  ReDim VV.V(2)
  Console.WriteLine "ReDim 5.V " & Err.Number
  Err.Clear
  Erase VV.V
  Console.WriteLine "Erase 5.V " & Err.Number
  Err.Clear
  Set VV = Nothing
  ReDim VV.V(2)
  Console.WriteLine "ReDim Nothing.V " & Err.Number
  Err.Clear
  Set O = Nothing
  Erase O.V
  Console.WriteLine "Erase Nothing.V " & Err.Number
  Err.Clear
  Console.WriteLine "end " & TypeName(H.V) & " " & UBound(H.V)
End Sub
