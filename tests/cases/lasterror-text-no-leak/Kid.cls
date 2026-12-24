VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

'Class_Terminate raises an error with a long description of its own: LastError takes that text, which Err
'lets go of when Class_Terminate ends (it becomes LastError's own). It handles the error itself: one that left
'Class_Terminate would end the program (VB6, 0.0.300).
Private Sub Class_Terminate()
  On Error Resume Next
  Err.Raise 1001, , String$(200, "t")
End Sub
