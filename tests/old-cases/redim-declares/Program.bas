Option Explicit
Type TP
  N As Long
  S As String
End Type
Dim MA() As Long

Sub Other()
  ReDim Q(2) As String
  Q(1) = "o"
  Console.WriteLine "c " & UBound(Q) & Q(1)
End Sub

Function Fresh() As Long
  ReDim Q(1) As Long
  Q(1) = Q(1) + 1
  Fresh = Q(1)
End Function

Static Sub Keeps(ByVal First As Boolean)
  If First Then ReDim K(2) As Long
  K(1) = K(1) + 1
  Console.WriteLine "k " & K(1)
End Sub

Sub Grow(A() As Long)
  ReDim A(5)
  A(5) = 55
End Sub

Sub Main()
  Dim I As Long
  Dim X As Long
  Console.Show
  ReDim Q(3) As Long
  Q(2) = 7
  Console.WriteLine "a " & LBound(Q) & " " & UBound(Q) & " " & Q(2) & " " & TypeName(Q)
  ReDim Preserve Q(5)
  Console.WriteLine "b " & UBound(Q) & " " & Q(2)
  Other
  Console.WriteLine "d " & Fresh & Fresh
  For I = 1 To 2
    ReDim W(I) As Byte
    W(0) = W(0) + 1
    Console.WriteLine "e " & UBound(W) & W(0) & TypeName(W)
  Next
  If I = 99 Then ReDim Z(3) As Long
  On Error Resume Next
  X = -1
  X = UBound(Z)
  Console.WriteLine "f " & X & " " & Err.Number & " " & TypeName(Z)
  Err.Clear
  On Error GoTo 0
  ReDim V(2)
  V(1) = "x"
  V(2) = 3
  Console.WriteLine "g " & TypeName(V) & " " & TypeName(V(1)) & " " & TypeName(V(2))
  ReDim A%(1), B$(1)
  Console.WriteLine "h " & TypeName(A) & " " & TypeName(B)
  ReDim R(1 To 2) As TP
  R(2).N = 4
  R(2).S = "s"
  Console.WriteLine "i " & LBound(R) & R(2).N & R(2).S
  ReDim KA(1) As Kid
  Set KA(0) = New Kid
  KA(0).N = 9
  Console.WriteLine "j " & TypeName(KA(0)) & " " & (KA(1) Is Nothing)
  ReDim KA(0)
  Console.WriteLine "j2"
  ReDim KN(1) As New Kid
  KN(1).N = 3
  Console.WriteLine "l " & KN(1).N
  Keeps True
  Keeps False
  ReDim G(1) As Long
  Grow G
  Console.WriteLine "m " & UBound(G) & G(5)
  ReDim M2(1 To 2, 0 To 1) As String
  M2(2, 1) = "q"
  Console.WriteLine "n " & UBound(M2, 1) & UBound(M2, 2) & M2(2, 1)
  ReDim M2(1 To 3, 4)
  Console.WriteLine "o " & UBound(M2, 1) & UBound(M2, 2) & "[" & M2(2, 1) & "]"
  ReDim MA(2) As Long
  Console.WriteLine "p " & UBound(MA)
  With R(2)
    ReDim WQ(2) As Long
    WQ(2) = .N
    Console.WriteLine "q " & WQ(2)
  End With
  Erase Q
  On Error Resume Next
  X = -1
  X = UBound(Q)
  Console.WriteLine "r " & X & " " & Err.Number
  Err.Clear
  On Error GoTo 0
  ReDim S1(1) As Long, S2(UBound(S1) + 2) As Long
  Console.WriteLine "s " & UBound(S2)
  Console.WriteLine "t"
End Sub
