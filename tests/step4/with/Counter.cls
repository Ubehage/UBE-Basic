VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Counter"
Option Explicit

Public Name As String
Public Total As Long
Public Child As Counter

Public Sub Add(ByVal N As Long)
    Total = Total + N
End Sub

Private Sub Class_Terminate()
    Console.WriteLine "end " & Name
End Sub
