VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Big"
'A class whose Class_Terminate has a frame of 32 KB, says in which phase it runs and raises an error when Fail is set.
Option Explicit
Public Tag As String
Public Fail As Boolean

Private Sub Class_Terminate()
  Dim A(0 To 8000) As Long
  A(5) = 1
  Console.WriteLine "big terminate " & Tag & " phase " & CStr(Phase)
  If Fail Then Err.Raise 777, , "thread-end terminate failed"
End Sub
