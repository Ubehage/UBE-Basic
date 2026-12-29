Option Explicit

Sub Main()
  Dim V As Variant
  Dim A(1 To 3) As Long
  Dim S() As String
  Dim D() As Long
  Dim B As Variant

  Console.Show
  On Error Resume Next
  'ReDim of an Empty Variant.
  ReDim V(2)
  Console.WriteLine "1 " & VarType(V) & " " & LBound(V) & " " & UBound(V) & " " & VarType(V(0)) & " " & Err.Number
  Err.Clear
  V(1) = 5
  ReDim Preserve V(4)
  Console.WriteLine "2 " & UBound(V) & " " & V(1) & " " & VarType(V(1)) & " " & Err.Number
  Err.Clear
  ReDim V(1 To 2, 0 To 3)
  Console.WriteLine "3 " & VarType(V) & " " & UBound(V, 1) & " " & UBound(V, 2) & " " & Err.Number
  Err.Clear
  'Typed array keeps its type.
  A(2) = 7
  V = A
  ReDim Preserve V(1 To 5)
  Console.WriteLine "4 " & VarType(V) & " " & UBound(V) & " " & V(2) & " " & VarType(V(5)) & " " & Err.Number
  Err.Clear
  ReDim V(0 To 1)
  Console.WriteLine "5 " & VarType(V) & " " & UBound(V) & " " & V(1) & " " & Err.Number
  Err.Clear
  ReDim S(1)
  S(1) = "a"
  V = S
  ReDim Preserve V(3)
  Console.WriteLine "6 " & VarType(V) & " [" & V(1) & "] [" & V(3) & "] " & Err.Number
  Err.Clear
  'A String in it.
  V = "text"
  ReDim V(2)
  Console.WriteLine "7 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = "text"
  ReDim Preserve V(2)
  Console.WriteLine "8 " & Err.Number & " " & VarType(V)
  Err.Clear
  'A number in it.
  V = 5
  ReDim V(2)
  Console.WriteLine "9 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = 5
  ReDim Preserve V(2)
  Console.WriteLine "10 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = Null
  ReDim V(2)
  Console.WriteLine "11 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = 2.5
  ReDim V(2)
  Console.WriteLine "12 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = True
  ReDim V(2)
  Console.WriteLine "13 " & Err.Number & " " & VarType(V)
  Err.Clear
  'Preserve changing a lower bound, or the first of two dimensions.
  ReDim V(1 To 3)
  ReDim Preserve V(0 To 3)
  Console.WriteLine "14 " & Err.Number & " " & LBound(V)
  Err.Clear
  ReDim V(1 To 2, 1 To 2)
  ReDim Preserve V(1 To 3, 1 To 2)
  Console.WriteLine "15 " & Err.Number & " " & UBound(V, 1)
  Err.Clear
  ReDim Preserve V(1 To 2, 1 To 5)
  Console.WriteLine "16 " & Err.Number & " " & UBound(V, 2)
  Err.Clear
  ReDim Preserve V(1 To 2)
  Console.WriteLine "17 " & Err.Number & " " & UBound(V, 1)
  Err.Clear
  'Upper below lower.
  ReDim V(3 To 1)
  Console.WriteLine "18 " & Err.Number & " " & VarType(V)
  Err.Clear
  'Erase, then ReDim.
  V = A
  Erase V
  ReDim V(1)
  Console.WriteLine "19 " & Err.Number & " " & VarType(V)
  Err.Clear
  'ReDim with As.
  ReDim V(2) As Long
  Console.WriteLine "20 " & Err.Number & " " & VarType(V)
  Err.Clear
  'An object in it.
  Set V = New Thing
  ReDim V(1)
  Console.WriteLine "21 " & Err.Number & " " & VarType(V)
  Err.Clear
  'A dynamic array never dimensioned, stored, then ReDim.
  V = D
  Console.WriteLine "22 " & VarType(V)
  ReDim V(2)
  Console.WriteLine "23 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  'An element that holds an array.
  ReDim V(1)
  V(1) = A
  Console.WriteLine "24 " & Err.Number
  Err.Clear
  'Bounds from Variants and Strings.
  B = "2"
  ReDim V(B)
  Console.WriteLine "25 " & Err.Number & " " & UBound(V)
  Err.Clear
  ReDim V(-1)
  Console.WriteLine "26 " & Err.Number & " " & VarType(V)
  Err.Clear
End Sub
