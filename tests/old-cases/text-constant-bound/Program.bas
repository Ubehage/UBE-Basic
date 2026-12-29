Option Explicit

Const K = "3"
Const H As String = " &H2 "
Private G(1 To "3") As Long

Sub Main()
  Console.Show
  Dim Q(1 To "3") As Long, W(K) As Long, X(H, "2.5") As Long
  Console.WriteLine LBound(Q) & " " & UBound(Q) & " " & UBound(W) & " " & UBound(X, 1) & " " & UBound(X, 2) & " " & UBound(G)
End Sub
