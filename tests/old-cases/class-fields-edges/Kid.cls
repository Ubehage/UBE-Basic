VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String

Private Sub Class_Terminate()
  Console.WriteLine "  end " & Name
End Sub
