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
End Sub

Private Sub Class_Terminate()
  On Error Resume Next
  Ended = (Ended + 1)
End Sub
