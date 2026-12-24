VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Big"
'A class whose Class_Terminate has a frame of 32 KB and lets go of the object it holds; it raises an error when Fail is set.
Option Explicit
Public Kid As Small
Public Fail As Boolean
Public Tag As String

Private Sub Class_Terminate()
  Dim A(0 To 8000) As Long
  A(5) = 1
  Console.WriteLine "big terminate " & Tag
  Set Kid = Nothing
  Console.WriteLine "big after kid " & Tag
  If Fail Then Err.Raise 1234, , "terminate failed"
End Sub
