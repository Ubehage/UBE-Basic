Option Explicit

Private Enum Color
  Red = 1
  Green = 2
End Enum

Dim M As Variant

Sub Main()
  Dim V As Variant
  Dim I As Long

  Console.Show
  On Error Resume Next
  ReDim V(2) As String
  V(2) = "k"
  Grow V
  Console.WriteLine "1 " & Err.Number & " " & VarType(V) & " " & UBound(V) & " [" & V(2) & "]"
  Err.Clear
  Copy V
  Console.WriteLine "2 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  Make V
  Console.WriteLine "3 " & Err.Number & " " & VarType(V) & " " & UBound(V)
  Err.Clear
  ReDim M(1 To 4) As Color
  M(2) = Green
  Console.WriteLine "4 " & Err.Number & " " & VarType(M) & " " & M(2) & " " & LBound(M)
  Err.Clear
  Grow M
  Console.WriteLine "5 " & Err.Number & " " & UBound(M) & " " & M(2)
  Err.Clear
  For I = 1 To 3
    Count
  Next I
End Sub

Sub Grow(P As Variant)
  ReDim Preserve P(5)
End Sub

Sub Copy(ByVal P As Variant)
  ReDim P(9)
End Sub

Sub Make(P As Variant)
  P = 5
  ReDim P(1) As Double
End Sub

Sub Count()
  Static S As Variant
  If IsEmpty(S) Then
    ReDim S(0) As Long
  Else
    ReDim Preserve S(UBound(S) + 1)
  End If
  S(UBound(S)) = UBound(S) * 10
  Console.WriteLine "6 " & UBound(S) & " " & S(UBound(S)) & " " & S(0)
End Sub
