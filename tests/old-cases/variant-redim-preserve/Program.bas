Option Explicit

Private Type Holder
  V As Variant
End Type

Dim Calls As Long

Sub Main()
  Dim V As Variant
  Dim A(1 To 3) As Long
  Dim R As Holder

  Console.Show
  On Error Resume Next
  A(2) = 7
  V = A
  ReDim Preserve V(5) As String
  Console.WriteLine "1 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  V = A
  ReDim Preserve V(1 To 5) As Variant
  Console.WriteLine "2 " & Err.Number & " " & VarType(V) & " " & UBound(V) & " " & V(2)
  Err.Clear
  ReDim V(2) As Thing
  Console.WriteLine "3 " & Err.Number & " " & VarType(V) & " " & TypeName(V) & " " & (V(1) Is Nothing)
  Err.Clear
  ReDim V(2) As Object
  Console.WriteLine "4 " & Err.Number & " " & VarType(V) & " " & TypeName(V)
  Err.Clear
  V = Gives()
  Console.WriteLine "5 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  ReDim R.V(3)
  Console.WriteLine "6 " & Err.Number & " " & VarType(R.V) & " " & UBound(R.V)
  Err.Clear
  V = 5
  ReDim Preserve V(-1)
  Console.WriteLine "7 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = 5
  Calls = 0
  ReDim Preserve V(Bump())
  Console.WriteLine "8 " & Err.Number & " " & VarType(V) & " " & Calls
  Err.Clear
  ReDim V(2) As Byte
  V(1) = 200
  ReDim Preserve V(4)
  Console.WriteLine "9 " & Err.Number & " " & VarType(V) & " " & V(1) & " " & VarType(V(4))
  Err.Clear
  ReDim V(1 To 2, 1 To 2)
  V(2, 2) = "x"
  ReDim Preserve V(1 To 2, 3 To 5)
  Console.WriteLine "10 " & Err.Number & " " & LBound(V, 2) & " " & UBound(V, 2) & " [" & V(2, 4) & "]"
  Err.Clear
  ReDim V(1 To 3)
  V(3) = "c"
  ReDim Preserve V(1 To 2)
  Console.WriteLine "11 " & Err.Number & " " & UBound(V)
  Err.Clear
  ReDim V(2)
  Set V(1) = New Thing
  ReDim Preserve V(0)
  Console.WriteLine "12 " & Err.Number & " " & UBound(V)
  Err.Clear
  ReDim V(2) As Date
  Console.WriteLine "13 " & Err.Number & " " & VarType(V) & " " & VarType(V(0))
  Err.Clear
  ReDim V(2) As Currency
  ReDim V(2) As Single
  Console.WriteLine "14 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(2) As Boolean
  Console.WriteLine "15 " & Err.Number & " " & VarType(V) & " " & V(0)
  Err.Clear
  ReDim V(2) As Integer
  ReDim V(2) As Double
  Console.WriteLine "16 " & Err.Number & " " & VarType(V)
  Err.Clear
  ReDim V(1 To 2, 1 To 3)
  ReDim Preserve V(1 To 2, 1 To 3, 1 To 2)
  Console.WriteLine "17 " & Err.Number & " " & UBound(V, 2)
  Err.Clear
End Sub

Function Gives() As Variant
  Dim W As Variant
  ReDim W(4)
  Gives = W
End Function

Function Bump() As Long
  Calls = Calls + 1
  Bump = 3
End Function
