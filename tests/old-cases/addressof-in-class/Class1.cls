VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Private Sub Run()
End Sub

Public Function Where() As LongPtr
  Where = AddressOf Run
End Function
