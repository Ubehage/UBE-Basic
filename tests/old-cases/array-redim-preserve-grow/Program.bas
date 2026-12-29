Type Pair
  Name As String
  Value As Long
End Type
Sub Main()
  Console.Show
  Dim A() As Long, S() As String, M() As Integer, P() As Pair, V As Variant
  Dim I As Long, Line As String, Bad As Long
  ReDim A(1 To 3)
  A(1) = 10: A(2) = 20: A(3) = 30
  ReDim Preserve A(1 To 2)
  ReDim Preserve A(1 To 5)
  Console.WriteLine A(1) & " " & A(2) & " " & A(3) & " " & A(4) & " " & A(5)
  ReDim S(0 To 1)
  S(0) = "a": S(1) = "b"
  ReDim Preserve S(0 To 0)
  ReDim Preserve S(0 To 2)
  Console.WriteLine "[" & S(0) & "][" & S(1) & "][" & S(2) & "]"
  ReDim M(1 To 2, 1 To 2)
  M(1, 1) = 1: M(2, 1) = 2: M(1, 2) = 3: M(2, 2) = 4
  ReDim Preserve M(1 To 2, 1 To 4)
  For I = 1 To 4
    Line = Line & M(1, I) & "," & M(2, I) & " "
  Next I
  Console.WriteLine Line
  ReDim P(0 To 0)
  P(0).Name = "p": P(0).Value = 7
  ReDim Preserve P(0 To 2)
  Console.WriteLine P(0).Name & P(0).Value & "[" & P(2).Name & "]" & P(2).Value
  V = Array(1, "two")
  ReDim Preserve V(0 To 3)
  Console.WriteLine V(0) & " " & V(1) & " " & IsEmpty(V(2)) & " " & UBound(V)
  Erase A
  For I = 1 To 5000
    ReDim Preserve S(0 To I)
    If (S(I) <> "") Then Bad = Bad + 1
    S(I) = CStr(I)
    ReDim Preserve A(1 To I)
    If (A(I) <> 0) Then Bad = Bad + 1
    A(I) = I
  Next I
  Console.WriteLine S(0) & " " & S(1) & " " & S(4999) & " " & S(5000) & " " & UBound(S) & " " & A(5000) & " " & Bad
End Sub
