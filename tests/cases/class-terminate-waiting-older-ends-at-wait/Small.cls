VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Small"
'A class whose Class_Terminate has a frame of 32 KB.
Option Explicit

Private Sub Class_Terminate()
  Dim A(0 To 8000) As Long
  A(5) = 1
  Console.WriteLine "small terminate " & A(5)
End Sub
