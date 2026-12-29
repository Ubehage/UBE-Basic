VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BadInit"
Option Explicit

Public X As Long

Private Sub Class_Initialize()
    Err.Raise 5
End Sub
