VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Plain"
'A class without a Class_Terminate whose fields hold a String, a Variant with an array of Strings, an object and a
'dynamic array of objects.
Option Explicit
Public Text As String
Public Values As Variant
Public One As Small
Private Many() As Small

'Fills the dynamic array with three objects.
Public Sub Fill()
  Dim I As Long
  ReDim Many(0 To 2)
  For I = 0 To 2
    Set Many(I) = New Small
  Next I
End Sub
