VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

'Its Class_Terminate fails with error 11 and has no handler.
Private Sub Class_Terminate()
  Dim Z As Long
  Z = 1 \ Z
End Sub
