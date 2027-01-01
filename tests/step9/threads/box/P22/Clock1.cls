VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Clock1"
Option Explicit
Public Event Beat(ByVal N As Long)
Public Sub Run(ByVal Times As Long)
    Dim i As Long
    For i = 1 To Times: RaiseEvent Beat(i): Next i
End Sub
