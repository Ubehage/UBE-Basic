VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Outer"
Option Explicit

Private M As Middle

Private Sub Class_Initialize()
  Set M = New Middle
End Sub

Public Property Get Part() As Middle
  Set Part = M
End Property
