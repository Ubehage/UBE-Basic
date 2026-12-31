Attribute VB_Name = "Carried"
' A thread uses the form of Sub Main's thread: its statements are done there while it waits.
Option Explicit

Sub Main()
    Dim t As Thread
    FCarried.Show
    Set t = CallNew Work
    Do While t.Running
        DoEvents
    Loop
    t.Wait
    Debug.Print "changes" & FCarried.Changes
    Unload FCarried
End Sub

Public Sub Work()
    Dim number As Long
    number = 5
    FCarried.Text1.Text = "one"
    number = 6
    FCarried.Text1.Text = "two"
    number = 7
    FCarried.Caption = "end"
    number = FCarried.Twice(number)
    Debug.Print "twice"; number
End Sub
