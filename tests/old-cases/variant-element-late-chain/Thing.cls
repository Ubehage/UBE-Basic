VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Thing"
Option Explicit
Public X As Long
Public Inner As Variant

Public Function Twice() As Long
  Twice = (X * 2)
End Function
