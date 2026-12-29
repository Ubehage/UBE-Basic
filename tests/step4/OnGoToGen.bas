Attribute VB_Name = "OnGoToGen"
Option Explicit
' On ... GoTo and On ... GoSub errors found when the code is made: one per procedure.

Private Type R
    A As Long
End Type

Sub Main()
    On 1 GoTo Here, Nowhere
Here:
End Sub

Sub IntoWith()
    Dim x As R
    On 1 GoSub Inside
    With x
Inside:
        .A = 1
    End With
End Sub

Sub NotANumber()
    Dim x As R
    On x GoTo Here
Here:
End Sub
