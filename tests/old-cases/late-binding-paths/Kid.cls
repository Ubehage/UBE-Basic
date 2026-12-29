VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Count As Long
Public Thing As Variant

Public Sub Add(ByVal N As Long)
  Count = (Count + N)
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function

Private Sub Class_Terminate()
  Console.WriteLine "  end " & Name
End Sub
