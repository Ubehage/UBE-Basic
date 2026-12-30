Attribute VB_Name = "Forms"
' A form that is changed while it is shown: objects-form.txt.
Option Explicit

Sub Main()
    Dim k As Long, other As FShape
    FShape.Show
    For k = 1 To 20
        FShape.Act k
        Set other = New FShape
        other.Act k
        Unload other
        Set other = Nothing
        DoEvents
        Stop
    Next
    Unload FShape
End Sub
