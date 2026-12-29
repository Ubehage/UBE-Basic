Attribute VB_Name = "GoSubGen"
Option Explicit
' GoSub errors found when the code is made: one per procedure.

Private Type R
    A As Long
End Type

Sub Main()
    GoSub Nowhere
End Sub

Sub IntoWith()
    Dim x As R
    GoSub Inside
    With x
Inside:
        .A = 1
    End With
End Sub

Sub OtherProc()
    GoSub There
End Sub

Sub HasThere()
There:
End Sub
