Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim D() As String
  Dim M(1 To 2, 1 To 3) As Integer
  Dim X(1) As Variant
  Dim O(1) As Object
  Dim B() As Byte
  Dim F(2) As Double
  Dim C(1) As Currency
  Dim T(1) As Date
  Dim L(1) As Boolean
  Dim G(1) As Single
  Dim S As String

  Console.Show
  On Error Resume Next
  'A whole array: a copy of its own, of its type.
  V = A
  Console.WriteLine "1 " & VarType(V) & " " & TypeName(V) & " " & IsArray(V) & " " & IsNumeric(V) & " " & IsEmpty(V) & " " & IsNull(V) & " " & IsObject(V)
  V = D
  Console.WriteLine "2 " & VarType(V) & " " & TypeName(V)
  ReDim D(1 To 2)
  D(2) = "dee"
  V = D
  W = V
  V = M
  Console.WriteLine "3 " & VarType(V) & " " & TypeName(V) & " " & VarType(W) & " " & TypeName(W)
  V = X
  Console.WriteLine "4 " & VarType(V) & " " & TypeName(V)
  V = O
  Console.WriteLine "5 " & VarType(V) & " " & TypeName(V)
  V = B
  Console.WriteLine "6 " & VarType(V) & " " & TypeName(V)
  V = F
  W = C
  Console.WriteLine "7 " & VarType(V) & " " & TypeName(V) & " " & VarType(W) & " " & TypeName(W)
  V = T
  W = L
  Console.WriteLine "8 " & VarType(V) & " " & TypeName(V) & " " & VarType(W) & " " & TypeName(W)
  V = G
  Console.WriteLine "9 " & VarType(V) & " " & TypeName(V)
  'The array a Function gives.
  V = Numbers()
  W = Split("p,q", ",")
  Console.WriteLine "10 " & VarType(V) & " " & TypeName(V) & " " & VarType(W) & " " & TypeName(W)
  'Passed to Variant parameters and a ParamArray.
  Show "11", A
  ShowByVal "12", D
  ShowAll "13", A, D, X
  V = Gives()
  Console.WriteLine "14 " & VarType(V) & " " & TypeName(V)
  'Not a value.
  S = CStr(V)
  Console.WriteLine "15 " & Err.Number
  Err.Clear
  W = V + 1
  Console.WriteLine "16 " & Err.Number
  Err.Clear
  If V = V Then S = "x"
  Console.WriteLine "17 " & Err.Number
  Err.Clear
  If V Then S = "y"
  Console.WriteLine "18 " & Err.Number
  Err.Clear
  S = Len(V)
  Console.WriteLine "19 " & Err.Number
  Err.Clear
  S = V & "z"
  Console.WriteLine "20 " & Err.Number
  Err.Clear
  'A value again, the array let go.
  V = 5
  Console.WriteLine "21 " & VarType(V) & " " & IsArray(V)
End Sub

Function Numbers() As Long()
  Dim R(2) As Long
  Numbers = R
End Function

Function Gives() As Variant
  Dim R(1 To 2) As String
  Gives = R
End Function

Sub Show(ByVal Label As String, P As Variant)
  Console.WriteLine Label & " " & VarType(P) & " " & TypeName(P)
End Sub

Sub ShowByVal(ByVal Label As String, ByVal P As Variant)
  Console.WriteLine Label & " " & VarType(P) & " " & TypeName(P)
End Sub

Sub ShowAll(ByVal Label As String, ParamArray P() As Variant)
  Console.WriteLine Label & " " & VarType(P(0)) & " " & VarType(P(1)) & " " & VarType(P(2)) & " " & TypeName(P(2))
End Sub
