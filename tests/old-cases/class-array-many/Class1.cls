VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Public Other As Class1
Private Name As String

Private Sub Class_Initialize()
  'Counted once made: an Initialize that fails (no memory for Name) makes no object and gets no Class_Terminate
  '(VB6; it counts since 0.0.300, when that error leaves Class_Initialize).
  Name = "object " & (Made + 1)
  Made = Made + 1
End Sub

Private Sub Class_Terminate()
  Ended = Ended + 1
End Sub

Public Function One() As Long
  One = 1
End Function
