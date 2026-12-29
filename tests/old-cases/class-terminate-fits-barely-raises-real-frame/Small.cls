VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Small"
'A class whose Class_Terminate counts the objects that ended, under On Error Resume Next.
Option Explicit

Private Sub Class_Terminate()
  On Error Resume Next
  SmallEnded = SmallEnded + 1
End Sub
