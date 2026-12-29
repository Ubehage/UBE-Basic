' An element of the array an object's Variant field holds (0.0.185): X.V(1), With X .V(1), Make().V(1), A(1).V(1).
' Read as VB6 reads it (measured 2026-12-15): the element's type, 13 for a field holding no array, 9 outside
' the bounds, 91 for Nothing, the indexes before the object is read (17: Drop lets go of X first, so 91).
' Stored into the field (owner, 2026-12-15: "Store it"; VB6 loses such a store, its lines 2, 3, 5, 9, 10,
' 12, 13, 23, 25 and 27 differ so): converted to the element's type (5: 3 in a Long array), Set, elements
' of an array in it (10), Bump passes a copy (11; a field of an object, as VB6).
Option Explicit
Dim X As Holder
Function Make() As Holder
  Set Make = New Holder
  Make.V = Array(10, 20, 30)
End Function
Function Drop() As Long
  Set X = Nothing
  Drop = 1
End Function
Sub Bump(Q As Variant)
  Q = Q + 100
End Sub
Sub Main()
  Dim A(2) As Long, Y As Holder, H(2) As Holder
  Console.Show
  On Error Resume Next
  Set X = New Holder
  X.V = Array(1, 2, 3)
  Console.WriteLine "1 " & X.V(1) & " " & Err.Number: Err.Clear
  X.V(1) = 9
  Console.WriteLine "2 " & X.V(1) & " " & Err.Number: Err.Clear
  X.V(2) = "s"
  Console.WriteLine "3 " & X.V(2) & " " & VarType(X.V(2)) & " " & Err.Number: Err.Clear
  A(1) = 4: X.V = A: X.V(1) = "x"
  Console.WriteLine "4 " & X.V(1) & " " & Err.Number: Err.Clear
  X.V(1) = 2.6
  Console.WriteLine "5 " & X.V(1) & " " & VarType(X.V(1)) & " " & Err.Number: Err.Clear
  Console.WriteLine "6 " & X.V(5) & " " & Err.Number: Err.Clear
  X.V = 5
  Console.WriteLine "7 " & X.V(1) & " " & Err.Number: Err.Clear
  X.V(1) = 3
  Console.WriteLine "8 " & X.V & " " & Err.Number: Err.Clear
  X.V = Array(1, 2)
  Set X.V(0) = New Thing
  Console.WriteLine "9 " & TypeName(X.V(0)) & " " & Err.Number: Err.Clear
  X.V = Array(Array(1, 2), 3)
  X.V(0)(1) = 7
  Console.WriteLine "10 " & X.V(0)(1) & " " & Err.Number: Err.Clear
  X.V = Array(1, 2)
  Bump X.V(1)
  Console.WriteLine "11 " & X.V(1) & " " & Err.Number: Err.Clear
  With X
    .V(0) = 44
    Console.WriteLine "12 " & .V(0) & " " & Err.Number: Err.Clear
  End With
  X.V(1) = X.V(1) + 1
  Console.WriteLine "13 " & X.V(1) & " " & Err.Number: Err.Clear
  Console.WriteLine "15 " & Make().V(2) & " " & Err.Number: Err.Clear
  Console.WriteLine "16 " & UBound(X.V) & " " & Err.Number: Err.Clear
  Set Y = X
  X.V = Array(1, 2)
  X.V(Drop()) = 8
  Console.WriteLine "17 " & (X Is Nothing) & " " & Y.V(1) & " " & Err.Number: Err.Clear
  Set X = Y
  Console.WriteLine "18 " & X.V(Drop()) & " " & Err.Number: Err.Clear
  Set X = Nothing
  Console.WriteLine "19 " & X.V(1) & " " & Err.Number: Err.Clear
  X.V(1) = 1
  Console.WriteLine "20 " & Err.Number: Err.Clear
  Set X = New Holder
  Dim B() As Long: ReDim B(1)
  X.V = Array(1, 2)
  X.V(1) = B
  Console.WriteLine "23 " & UBound(X.V(1)) & " " & Err.Number: Err.Clear
  Console.WriteLine "24 " & X.V(1, 1) & " " & Err.Number: Err.Clear
  X.V = Array(1, 2, 3)
  Set H(1) = X
  H(1).V(1) = 5
  Console.WriteLine "25 " & X.V(1) & " " & Err.Number: Err.Clear
  Make().V(1) = 5
  Console.WriteLine "26 " & Err.Number: Err.Clear
  Set H(1).V(2) = New Thing
  Console.WriteLine "27 " & TypeName(X.V(2)) & " " & Err.Number: Err.Clear
  Console.WriteLine "28 " & Make().V(2) & " " & H(1).V(0) & " " & Err.Number: Err.Clear
  Console.WriteLine "29 " & H(2).V(0) & " " & Err.Number: Err.Clear
  H(2).V(0) = 1
  Console.WriteLine "30 " & Err.Number: Err.Clear
End Sub
