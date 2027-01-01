Attribute VB_Name = "Main"
Option Explicit
Public Beats As Long, BeatID As Long
Sub Main()
    TkStart "P22", 40
    FMain.Show
    Set FMain.C = New Clock1
    CallNew Boss()
End Sub
Sub Boss()
    Dim J As Thread
    WaitForm "P22 events of a class"
    Set J = CallNew FMain.C.Run(500)
    J.Wait
    CheckIs Beats, 500, "events": CheckIs FMain.lblA.Caption, "500", "label"
    CheckIs BeatID, J.ID, "event of a class: on the raising thread"
    Set FMain.C = Nothing
    Unload FMain
    TkDone
End Sub
