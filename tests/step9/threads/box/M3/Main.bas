Attribute VB_Name = "Main"
Option Explicit
Public MainID As Long
Sub Main()
    TkStart "M3", 20
    MainID = App.ThreadID
    FMain.Show
    CallNew Work()
End Sub
Sub Work()
    FMain.txtA.Text = "x"
    FMain.barA.Poke
    Unload FMain
    TkDone
End Sub
