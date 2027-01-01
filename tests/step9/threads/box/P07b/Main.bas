Attribute VB_Name = "Main"
Option Explicit
Sub Main()
    TkStart "P07b", 25
    FMain.Show
    CallNew Work()
End Sub
Sub Work()
    WaitForm "P07b error in an event"
    CallNew Closer()
    On Error Resume Next
    FMain.txtA.Text = "x"
    Note "WRONG the worker went on, Err " & Err.Number
    Unload FMain
    TkDone
End Sub
Sub Closer()
    Pause 2500
    Note "Enter for the message box"
    Key kEnter
    Pause 3000
    Note "WRONG still running after the message box"
End Sub
