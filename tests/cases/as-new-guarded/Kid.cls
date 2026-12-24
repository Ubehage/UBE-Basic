VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String

Private Sub Class_Initialize()
  On Error Resume Next
  Made = (Made + 1)
  Name = "k" & Made
  Console.WriteLine "  init " & Name
  If (Mode = 1) Then ReDim A(1 To 5)
  If (Mode = 2) Then Set G = Nothing
  If (Mode = 3) Then Erase A
End Sub

Private Sub Class_Terminate()
  On Error Resume Next
  Console.WriteLine "  end " & Name
End Sub
