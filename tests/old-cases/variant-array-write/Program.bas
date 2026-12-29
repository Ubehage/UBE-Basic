Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim M(1 To 2, 1 To 3) As Integer
  Dim S(2) As String
  Dim X(2) As Variant
  Dim B(1) As Byte
  Dim D(1) As Double
  Dim L(1) As Boolean
  Dim O(1) As Object
  Dim Col As Thing
  Dim N As Long

  Console.Show
  On Error Resume Next
  'Into a Long().
  V = A
  V(2) = 5
  Console.WriteLine "1 " & V(2) & " " & VarType(V(2)) & " " & A(2) & " " & VarType(V)
  V(1) = "8"
  Console.WriteLine "2 " & V(1) & " " & VarType(V(1)) & " " & Err.Number
  Err.Clear
  V(1) = "x"
  Console.WriteLine "3 " & V(1) & " " & Err.Number
  Err.Clear
  V(1) = 3000000000#
  Console.WriteLine "4 " & V(1) & " " & Err.Number
  Err.Clear
  V(3) = 2.5
  Console.WriteLine "5 " & V(3) & " " & Err.Number
  V(3) = 3.5
  Console.WriteLine "6 " & V(3) & " " & Err.Number
  V(4) = 1
  Console.WriteLine "7 " & Err.Number
  Err.Clear
  V(0) = 1
  Console.WriteLine "8 " & Err.Number
  Err.Clear
  V(1, 1) = 1
  Console.WriteLine "9 " & Err.Number
  Err.Clear
  V(1) = Null
  Console.WriteLine "10 " & V(1) & " " & Err.Number
  Err.Clear
  V(1) = Empty
  Console.WriteLine "11 " & V(1) & " " & Err.Number
  Err.Clear
  V(1) = True
  Console.WriteLine "12 " & V(1) & " " & Err.Number
  Err.Clear
  'Two dimensions, Integer.
  V = M
  V(2, 3) = 23
  V(1, 1) = 40000
  Console.WriteLine "13 " & V(2, 3) & " " & V(1, 1) & " " & Err.Number & " " & VarType(V(2, 3))
  Err.Clear
  V(2) = 1
  Console.WriteLine "14 " & Err.Number
  Err.Clear
  'String().
  V = S
  V(1) = 12
  V(2) = 2.5
  V(0) = True
  Console.WriteLine "15 [" & V(0) & "] [" & V(1) & "] [" & V(2) & "] " & VarType(V(1))
  V(0) = Null
  Console.WriteLine "16 [" & V(0) & "] " & Err.Number
  Err.Clear
  'Variant(): keeps the value's type.
  V = X
  V(0) = 7
  V(1) = "s"
  V(2) = 2.5
  Console.WriteLine "17 " & VarType(V(0)) & " " & VarType(V(1)) & " " & VarType(V(2)) & " " & VarType(X(0))
  V(0) = Null
  Console.WriteLine "18 " & VarType(V(0))
  V(1) = A
  Console.WriteLine "19 " & VarType(V(1)) & " " & V(1)(2)
  'Nested: in place.
  V(1)(2) = 99
  Console.WriteLine "20 " & V(1)(2) & " " & Err.Number
  Err.Clear
  V(1)(2) = "y"
  Console.WriteLine "21 " & V(1)(2) & " " & Err.Number
  Err.Clear
  V(1)(9) = 1
  Console.WriteLine "22 " & Err.Number
  Err.Clear
  V(0)(1) = 1
  Console.WriteLine "23 " & Err.Number
  Err.Clear
  W = V
  W(1)(2) = 55
  Console.WriteLine "24 " & V(1)(2) & " " & W(1)(2)
  'Byte, Double, Boolean.
  V = B
  V(0) = 255
  V(1) = 256
  Console.WriteLine "25 " & V(0) & " " & V(1) & " " & Err.Number
  Err.Clear
  V(1) = True
  Console.WriteLine "26 " & V(1) & " " & Err.Number
  Err.Clear
  V = D
  V(0) = "1.5"
  Console.WriteLine "27 " & V(0) & " " & Err.Number
  Err.Clear
  V = L
  V(0) = 5
  V(1) = "True"
  Console.WriteLine "28 " & V(0) & " " & V(1) & " " & Err.Number
  Err.Clear
  'Objects.
  V = O
  Set Col = New Thing
  Set V(0) = Col
  Console.WriteLine "29 " & TypeName(V(0)) & " " & Err.Number & " " & (V(0) Is Col)
  Err.Clear
  V(1) = 5
  Console.WriteLine "30 " & Err.Number
  Err.Clear
  V = X
  Set V(0) = Col
  Console.WriteLine "31 " & VarType(V(0)) & " " & Err.Number
  Err.Clear
  Set V(1) = Nothing
  Console.WriteLine "32 " & VarType(V(1)) & " " & Err.Number
  Err.Clear
  V = A
  Set V(1) = Col
  Console.WriteLine "33 " & Err.Number
  Err.Clear
  'Not an array.
  V = 5
  V(0) = 1
  Console.WriteLine "34 " & Err.Number & " " & V
  Err.Clear
  V = Empty
  V(0) = 1
  Console.WriteLine "35 " & Err.Number & " " & VarType(V)
  Err.Clear
  'Index and value order.
  V = A
  N = 1
  V(Bump(N)) = Bump(N)
  Console.WriteLine "36 " & V(1) & " " & V(2) & " " & V(3) & " " & N
  V(Fail()) = Bump(N)
  Console.WriteLine "37 " & Err.Number & " " & N
  Err.Clear
  V(1) = Fail()
  Console.WriteLine "38 " & Err.Number & " " & V(1)
  Err.Clear
  V(9) = Bump(N)
  Console.WriteLine "39 " & Err.Number & " " & N
  Err.Clear
  V(1) = "x" & Bump(N)
  Console.WriteLine "40 " & Err.Number & " " & N
  Err.Clear
End Sub

Function Bump(N As Long) As Long
  N = N + 1
  Bump = N
End Function

Function Fail() As Long
  Err.Raise 5
End Function
