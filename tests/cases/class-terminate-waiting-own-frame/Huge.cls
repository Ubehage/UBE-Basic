VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Huge"
'A class whose Class_Terminate has a frame of 192 KB (three records of 64 KB).
Option Explicit

Private Sub Class_Terminate()
  Dim A As TH
  Dim B As TH
  Dim C As TH
  A.P.P.P.P.P.P.A = 1
  B.P.P.P.P.P.P.A = A.P.P.P.P.P.P.A
  C.P.P.P.P.P.P.A = B.P.P.P.P.P.P.A
  Console.WriteLine "huge terminate " & C.P.P.P.P.P.P.A
End Sub
