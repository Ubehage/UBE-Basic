VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Tiny"
'A class with a small Class_Terminate, which counts.
Option Explicit

Private Sub Class_Terminate()
  Ended = Ended + 1
End Sub
