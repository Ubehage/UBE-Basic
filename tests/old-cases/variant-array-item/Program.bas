Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim M(1 To 2, 1 To 3) As Integer
  Dim X(1) As Variant
  Dim S(2) As String
  Dim F(1) As Double
  Dim B(1) As Byte
  Dim L(1) As Boolean
  Dim C(1) As Currency
  Dim T(1) As Date
  Dim G(1) As Single
  Dim O(1) As Object
  Dim Text As String
  Dim N As Long
  Dim I As Variant

  Console.Show
  On Error Resume Next
  A(2) = 5
  V = A
  Console.WriteLine "1 " & V(2) & " " & VarType(V(2)) & " " & V(1)
  M(2, 3) = 23
  M(1, 2) = 12
  V = M
  Console.WriteLine "2 " & V(2, 3) & " " & V(1, 2) & " " & V(1, 1) & " " & VarType(V(1, 1))
  S(1) = "one"
  V = S
  Console.WriteLine "3 [" & V(1) & "] [" & V(0) & "] " & VarType(V(0)) & " " & Len(V(1))
  F(1) = 2.5
  B(1) = 200
  L(1) = True
  V = F
  W = B
  Console.WriteLine "4 " & (V(1) * 2) & " " & VarType(V(1)) & " " & W(1) & " " & VarType(W(1))
  V = L
  W = C
  Console.WriteLine "5 " & V(1) & " " & VarType(V(1)) & " " & VarType(W(0))
  V = T
  W = G
  Console.WriteLine "6 " & VarType(V(0)) & " " & VarType(W(0))
  V = O
  Console.WriteLine "7 " & VarType(V(0)) & " " & TypeName(V(0))
  'Variant elements, arrays in arrays.
  X(0) = 7
  X(1) = "x"
  V = X
  Console.WriteLine "8 " & V(0) & " " & V(1) & " " & VarType(V(0)) & " " & VarType(V(1))
  V = A
  X(1) = V
  Console.WriteLine "9 " & X(1)(2) & " " & VarType(X(1))
  W = X
  Console.WriteLine "10 " & W(1)(2) & " " & UBound(W(1)) & " " & VarType(W(1))
  V = W(1)
  Console.WriteLine "11 " & V(2) & " " & VarType(V)
  Console.WriteLine "12 " & Gives()(1) & " " & First(A) & " " & Many(A, S)
  'Indexes: a variable, a Variant, a Double (rounded half to even), an expression.
  N = 2
  I = "3"
  V = A
  Console.WriteLine "13 " & V(N) & " " & V(I) & " " & V(1.5) & " " & V(N - 1) & " " & V(2.5)
  'Errors.
  Text = V(4)
  Console.WriteLine "14 " & Err.Number
  Err.Clear
  Text = V(0)
  Console.WriteLine "15 " & Err.Number
  Err.Clear
  Text = V(1, 1)
  Console.WriteLine "16 " & Err.Number
  Err.Clear
  V = 5
  Text = V(0)
  Console.WriteLine "17 " & Err.Number
  Err.Clear
  V = Empty
  Text = V(0)
  Console.WriteLine "18 " & Err.Number
  Err.Clear
  V = X
  Text = V(0)(0)
  Console.WriteLine "19 " & Err.Number
  Err.Clear
  Text = CStr(V(1))
  Console.WriteLine "20 " & Err.Number
  Err.Clear
End Sub

Function Gives() As Variant
  Gives = Split("a,b", ",")
End Function

Function First(P As Variant) As Long
  First = P(LBound(P))
End Function

Function Many(ParamArray P() As Variant) As String
  Many = P(0)(2) & P(1)(1)
End Function
