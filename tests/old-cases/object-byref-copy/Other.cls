VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Other"
Option Explicit

Public Name As String

Private Sub Class_Terminate()
  Console.WriteLine "  end other " & Name
End Sub
