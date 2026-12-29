' A Variant's value read where VB6 reads it (0.0.96): elements of Variant arrays (fixed and dynamic) into
' Long and String elements, a Function's Variant, arguments for ByVal Long and String parameters, a copy in
' parentheses for a ByRef Long, a For's end, and conditions of If and Do (Null is False).
Option Explicit
Function Make(ByVal N As Long)
  Make = N * 2
End Function
Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function
Sub Show(ByVal Text As String)
  Console.WriteLine "[" & Text & "]"
End Sub
Sub Bump(N As Long)
  N = N + 1
  Console.WriteLine "Bump " & N
End Sub
Sub Main()
  Console.Show
  Dim A(1 To 3) As Variant
  Dim D() As Variant
  Dim L(1 To 3) As Long
  Dim T(1 To 2) As String
  Dim V
  Dim K As Long
  Dim N As Long
  A(1) = 5
  A(2) = "7"
  A(3) = 1.5
  L(1) = A(1)
  L(2) = A(2)
  L(3) = A(3)
  T(1) = A(3)
  Console.WriteLine L(1) & " " & L(2) & " " & L(3) & " " & T(1)
  ReDim D(2)
  D(0) = "abc"
  T(2) = D(0)
  Console.WriteLine T(2) & D(0) & Len(D(0))
  N = Make(21)
  Console.WriteLine N & " " & Make(4) & " " & Len(Make(500))
  Console.WriteLine Twice(A(2))
  Show A(3)
  Show Make(3)
  V = 41
  Bump (V)
  N = 0
  For K = 1 To A(1)
    N = N + K
  Next K
  Console.WriteLine "For: " & N
  If A(1) Then Console.WriteLine "5 is True"
  V = Null
  Do Until V
    Console.WriteLine "Until Null runs once"
    Exit Do
  Loop
  K = 0
  Do
    Console.WriteLine "loop " & A(K + 1)
    K = K + 1
  Loop While K < 2
End Sub
