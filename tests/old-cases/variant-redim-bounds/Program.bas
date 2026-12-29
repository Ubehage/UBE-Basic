Option Explicit

Sub Main()
  Dim V As Variant
  Dim A(1 To 3) As Long
  Dim D() As Long

  Console.Show
  On Error Resume Next
  'Upper below lower, on each kind of Variant.
  V = Empty
  ReDim V(3 To 1)
  Console.WriteLine "1 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(3 To 1)
  Console.WriteLine "2 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = A
  ReDim V(3 To 1)
  Console.WriteLine "3 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = A
  ReDim V(-1)
  Console.WriteLine "4 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(-1)
  Console.WriteLine "5 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = 5
  ReDim V(-1)
  Console.WriteLine "6 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = 5
  ReDim V(3 To 1)
  Console.WriteLine "7 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(0 To -1)
  Console.WriteLine "8 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(5 To 4)
  Console.WriteLine "9 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(5 To 3)
  Console.WriteLine "10 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim Preserve V(3 To 1)
  Console.WriteLine "11 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  ReDim V(2)
  ReDim Preserve V(-1)
  Console.WriteLine "12 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  ReDim V(1 To 2, 1 To 2)
  ReDim V(1 To 2, 3 To 1)
  Console.WriteLine "13 " & Err.Number & " " & VarType(V)
  Err.Clear
  'A typed dynamic array, for comparison.
  ReDim D(3 To 1)
  Console.WriteLine "14 " & Err.Number
  Err.Clear
  ReDim D(-1)
  Console.WriteLine "15 " & Err.Number
  Err.Clear
  'ReDim ... As on a Variant.
  V = Empty
  ReDim V(2) As Long
  Console.WriteLine "16 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2)
  ReDim V(2) As Long
  Console.WriteLine "17 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = "s"
  ReDim V(2) As String
  Console.WriteLine "18 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = A
  ReDim V(2) As String
  Console.WriteLine "19 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = A
  ReDim Preserve V(5) As Long
  Console.WriteLine "20 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  V = A
  ReDim V(2) As Variant
  Console.WriteLine "21 " & Err.Number & " " & VarType(V)
  Err.Clear
  'Preserve of the lower bound, more.
  ReDim V(1 To 3)
  V(1) = "a"
  V(3) = "c"
  ReDim Preserve V(5 To 9)
  Console.WriteLine "22 " & Err.Number & " " & LBound(V) & " " & UBound(V) & " [" & V(5) & "] [" & V(7) & "]"
  Err.Clear
  V = A
  V(1) = 1
  ReDim Preserve V(0 To 1)
  Console.WriteLine "23 " & Err.Number & " " & LBound(V) & " " & V(0) & " " & V(1)
  Err.Clear
  ReDim V(1 To 2, 1 To 2)
  ReDim Preserve V(1 To 2, 0 To 2)
  Console.WriteLine "24 " & Err.Number & " " & LBound(V, 2)
  Err.Clear
  ReDim D(1 To 3)
  ReDim Preserve D(0 To 3)
  Console.WriteLine "25 " & Err.Number & " " & LBound(D)
  Err.Clear
  'Erase on the Variant's own array, keeps the type.
  ReDim V(2)
  V(1) = 3
  Erase V
  Console.WriteLine "26 " & VarType(V)
  ReDim Preserve V(1)
  Console.WriteLine "27 " & Err.Number & " " & UBound(V) & " " & VarType(V(1))
  Err.Clear
End Sub
