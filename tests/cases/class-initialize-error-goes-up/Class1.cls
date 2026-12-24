VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

'Its Class_Initialize fails with error 6 and has no handler.
Private Sub Class_Initialize()
  Dim B As Byte
  B = 200
  B = B + B
End Sub
