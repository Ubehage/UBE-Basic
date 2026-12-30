VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "COther"
Option Explicit
Implements IThing
Public Tag As String
Private Function IThing_Number() As Long
    IThing_Number = 7
End Function
Private Sub Class_Terminate()
    Say "  end of COther " & Tag
End Sub
