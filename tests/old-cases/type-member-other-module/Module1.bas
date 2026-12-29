Attribute VB_Name = "Module1"
Option Explicit
Type TA
  B As Byte
  P As TP
  Q(1 To 2) As TP
  R As Module2.TP
  F As EB
End Type
Sub Main()
  Dim X As TA, Y As TA
  Dim H As Holder
  Console.Show
  X.P.L = 5: X.Q(2).S = "hi": X.R.D = 1.5
  ReDim X.P.A(1 To 3): X.P.A(3) = 33
  X.Q(1).V = "var"
  X.F = One
  Y = X
  X.Q(2).S = "changed": X.P.A(3) = 0
  Console.WriteLine CStr(Len(X)) & " " & CStr(Len(X.P)) & " " & CStr(Y.P.L) & " " & Y.Q(2).S & " " & CStr(Y.R.D)
  Console.WriteLine CStr(Y.P.A(3)) & " " & Y.Q(1).V & " " & CStr(Y.F) & " " & CStr(Len(Y.F))
  Fill X.P
  Console.WriteLine CStr(X.P.L) & " " & X.P.S
  Set H = New Holder
  Console.WriteLine H.Run()
End Sub
Sub Fill(T As TP)
  T.L = 9
  T.S = "filled"
End Sub
