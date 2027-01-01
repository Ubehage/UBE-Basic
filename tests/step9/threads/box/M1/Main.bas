Attribute VB_Name = "Main"
Option Explicit
Public Ticks As Long
Sub Main()
    TkStart "M1", 30
    FMain.Show
    CallNew User()
End Sub
Sub User()
    Dim N As Long
    WaitForm "M1 menu": Pause 300
    Click FMain.hWnd, 200, 100
    Key 70, kAlt
    Pause 500: N = AtomicAdd(Ticks, 0): Pause 4500
    Note ":: ticks of a 100 ms timer in 4.5 s with the menu open: " & AtomicAdd(Ticks, 0) - N
    Key kEsc: Pause 200
    Unload FMain: TkDone
End Sub
