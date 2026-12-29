VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Small"
'A class with a small Class_Terminate.
Option Explicit
Public Tag As String

Private Sub Class_Terminate()
  Console.WriteLine "small terminate " & Tag
End Sub
