VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub
