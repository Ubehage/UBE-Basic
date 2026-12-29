VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Hearing"
Option Explicit

Public WithEvents Source As Adder
Public Heard As Long

Private Sub Source_Passed(ByVal Sum As Long)
    Heard = Sum
End Sub
