VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Public Other As Class1
Public Number As Long

Private Sub Class_Terminate()
  Ended = Ended + 1
  If (Number <> Expected) Then Wrong = Wrong + 1
  Expected = Expected - 1
End Sub
