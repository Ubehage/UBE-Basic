VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Node"
Option Explicit

Public Inner As New Node
Public Depth As Long

Private Sub Class_Initialize()
  On Error Resume Next
  Made = (Made + 1)
  Inner.Depth = Made
End Sub
