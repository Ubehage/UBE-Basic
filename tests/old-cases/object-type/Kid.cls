VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Thing As Object

Private Sub Class_Terminate()
  Console.WriteLine "  end kid " & Name
End Sub
