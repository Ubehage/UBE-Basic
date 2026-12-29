Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim D() As String
  Dim L() As Long
  Dim M(1 To 2, 1 To 3) As Integer
  Dim X(1) As Variant
  Dim S As String

  Console.Show
  On Error Resume Next
  'Array: a Variant array from 0.
  V = Array(1, "two", 3.5)
  Console.WriteLine "1 " & VarType(V) & " " & TypeName(V) & " " & LBound(V) & " " & UBound(V) & " " & V(1) & " " & VarType(V(0)) & " " & VarType(V(2)) & " " & IsArray(V)
  V = Array()
  Console.WriteLine "2 " & VarType(V) & " " & LBound(V) & " " & UBound(V) & " " & IsArray(V)
  'A typed array: a copy, of its type.
  A(2) = 5
  V = A
  A(2) = 6
  Console.WriteLine "3 " & VarType(V) & " " & TypeName(V) & " " & LBound(V) & " " & UBound(V) & " " & V(2) & " " & VarType(V(2)) & " " & A(2)
  W = V
  Console.WriteLine "4 " & VarType(W) & " " & W(2) & " " & W(1)
  'A dynamic array without elements.
  V = D
  Console.WriteLine "5 " & VarType(V) & " " & TypeName(V) & " " & IsArray(V)
  S = CStr(UBound(V))
  Console.WriteLine "6 " & Err.Number
  Err.Clear
  ReDim D(1 To 2)
  D(2) = "dee"
  V = D
  D(2) = "changed"
  Console.WriteLine "7 " & VarType(V) & " " & V(2) & " " & UBound(V)
  'Back into a typed array: the same type only.
  V = A
  L = V
  Console.WriteLine "8 " & Err.Number & " " & LBound(L) & " " & UBound(L) & " " & L(2)
  Err.Clear
  L = Array(1, 2)
  Console.WriteLine "9 " & Err.Number & " " & UBound(L)
  Err.Clear
  'Arrays in arrays.
  V = Array(Array(1, 2), "b")
  Console.WriteLine "10 " & V(0)(1) & " " & VarType(V(0)) & " " & UBound(V(0)) & " " & V(1)
  W = V(0)
  Console.WriteLine "11 " & VarType(W) & " " & W(0)
  'Two dimensions.
  M(2, 3) = 23
  V = M
  Console.WriteLine "12 " & VarType(V) & " " & UBound(V, 1) & " " & UBound(V, 2) & " " & LBound(V, 2) & " " & V(2, 3) & " " & V(1, 1)
  S = CStr(UBound(V, 3))
  Console.WriteLine "13 " & Err.Number
  Err.Clear
  'A Variant array.
  X(1) = "q"
  V = X
  Console.WriteLine "14 " & VarType(V) & " " & V(1) & " " & VarType(V(0))
  'Errors.
  V = Array(1, 2)
  S = V(5)
  Console.WriteLine "15 " & Err.Number
  Err.Clear
  S = V(0, 0)
  Console.WriteLine "16 " & Err.Number
  Err.Clear
  V = 5
  S = V(0)
  Console.WriteLine "17 " & Err.Number
  Err.Clear
  S = CStr(LBound(V))
  Console.WriteLine "18 " & Err.Number
  Err.Clear
  V = Array(1, 2)
  S = CStr(V)
  Console.WriteLine "19 " & Err.Number
  Err.Clear
  W = V + 1
  Console.WriteLine "20 " & Err.Number
  Err.Clear
  Console.WriteLine "21 " & IsEmpty(V) & " " & IsNull(V) & " " & IsNumeric(V)
  'Erase: a Variant array keeps its type, without elements.
  V = Array(1, 2)
  Erase V
  Console.WriteLine "22 " & VarType(V) & " " & IsArray(V)
  S = CStr(UBound(V))
  Console.WriteLine "23 " & Err.Number
  Err.Clear
  'Passed and given back.
  V = Array(1, 2)
  ShowFirst V
  ShowFirstByVal V
  V = Gives()
  Console.WriteLine "24 " & VarType(V) & " " & V(1)
  Console.WriteLine "25 " & Join(Array("a", "b"), "-")
  V = Split("p,q", ",")
  Console.WriteLine "26 " & VarType(V) & " " & V(1)
End Sub

Function Gives() As Variant
  Gives = Array("x", "y")
End Function

Sub ShowFirst(X As Variant)
  Console.WriteLine "27 " & X(0) & " " & VarType(X)
End Sub

Sub ShowFirstByVal(ByVal X As Variant)
  Console.WriteLine "28 " & X(1) & " " & UBound(X)
End Sub
