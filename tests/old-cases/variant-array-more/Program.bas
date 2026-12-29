Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim L() As Long
  Dim D() As String
  Dim X() As Variant
  Dim S As String

  Console.Show
  On Error Resume Next
  'Array: a Variant array from 0.
  V = Array(1, "two", 3.5)
  Console.WriteLine "1 " & VarType(V) & " " & TypeName(V) & " " & LBound(V) & " " & UBound(V) & " " & V(1) & " " & VarType(V(0)) & " " & VarType(V(2))
  V = Array()
  Console.WriteLine "2 " & VarType(V) & " " & LBound(V) & " " & UBound(V)
  V = Array(Array(1, 2), "b")
  Console.WriteLine "3 " & V(0)(1) & " " & UBound(V(0)) & " " & V(1)
  Console.WriteLine "4 " & Join(Array("a", "b", 3), "-") & " " & Join(Array("x", "y"))
  'Erase: the VarType stays, the elements go.
  V = Array(1, 2)
  Erase V
  Console.WriteLine "5 " & VarType(V) & " " & IsArray(V)
  S = CStr(UBound(V))
  Console.WriteLine "6 " & Err.Number
  Err.Clear
  V = A
  Erase V
  Console.WriteLine "7 " & VarType(V)
  V = 5
  Erase V
  Console.WriteLine "8 " & Err.Number & " " & VarType(V)
  Err.Clear
  'Back into a typed array: the same type only.
  A(2) = 22
  V = A
  L = V
  Console.WriteLine "9 " & Err.Number & " " & LBound(L) & " " & UBound(L) & " " & L(2)
  Err.Clear
  L = Array(1, 2)
  Console.WriteLine "10 " & Err.Number & " " & UBound(L)
  Err.Clear
  V = Split("p,q", ",")
  D = V
  Console.WriteLine "11 " & Err.Number & " " & D(1)
  Err.Clear
  X = Array(4, "five")
  Console.WriteLine "12 " & Err.Number & " " & X(1) & " " & UBound(X)
  Err.Clear
  V = 7
  L = V
  Console.WriteLine "13 " & Err.Number & " " & UBound(L)
  Err.Clear
  'Join of the array a Variant holds.
  V = Split("p,q", ",")
  Console.WriteLine "14 " & Join(V, "+")
  V = Array("m", 1)
  Console.WriteLine "15 " & Join(V, "+")
  V = A
  S = Join(V, "+")
  Console.WriteLine "16 " & Err.Number
  Err.Clear
  V = 5
  S = Join(V, "+")
  Console.WriteLine "17 " & Err.Number
  Err.Clear
End Sub
