VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Small"
'A class whose Class_Terminate counts the objects that ended.
Option Explicit

Private Sub Class_Terminate()
  SmallEnded = SmallEnded + 1
End Sub
