Option Explicit

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim M(-2 To 2, 5 To 6) As Integer
  Dim D() As String
  Dim S As String
  Dim N As Long

  Console.Show
  On Error Resume Next
  V = A
  Console.WriteLine "1 " & LBound(V) & " " & UBound(V) & " " & LBound(V, 1) & " " & UBound(V, 1)
  V = M
  Console.WriteLine "2 " & LBound(V) & " " & UBound(V) & " " & LBound(V, 2) & " " & UBound(V, 2)
  W = UBound(V, 2)
  Console.WriteLine "3 " & VarType(W)
  N = 2
  Console.WriteLine "4 " & UBound(V, N) & " " & UBound(V, "1")
  'Dimensions it has not.
  S = CStr(UBound(V, 3))
  Console.WriteLine "5 " & Err.Number
  Err.Clear
  S = CStr(LBound(V, 0))
  Console.WriteLine "6 " & Err.Number
  Err.Clear
  'No elements.
  V = D
  S = CStr(UBound(V))
  Console.WriteLine "7 " & Err.Number
  Err.Clear
  ReDim D(4 To 9)
  V = D
  Console.WriteLine "8 " & LBound(V) & " " & UBound(V)
  'No array.
  V = 5
  S = CStr(LBound(V))
  Console.WriteLine "9 " & Err.Number
  Err.Clear
  V = Empty
  S = CStr(UBound(V))
  Console.WriteLine "10 " & Err.Number
  Err.Clear
  'A Function's array and a parameter.
  Console.WriteLine "11 " & UBound(Gives()) & " " & Count(A)
End Sub

Function Gives() As Variant
  Dim R(7) As Byte
  Gives = R
End Function

Function Count(P As Variant) As Long
  Count = UBound(P) - LBound(P) + 1
End Function
