Attribute VB_Name = "Main"
Option Explicit
Private OneBack As Long
Sub Main()
    TkStart "M4", 20
    CallNew Work()
    FOne.Show vbModal
    AtomicExchange OneBack, 1
    Note ":: Main is back"
End Sub
Sub Second()
    FTwo.Show vbModal
    Unload FTwo                           ' (a thread lives while a form of its is loaded, also a hidden one)
End Sub
Sub Work()
    Dim J As Thread
    WaitForm "M4 one"
    Set J = CallNew Second()
    WaitForm "M4 two"
    FOne.Hide
    Pause 2000
    Note ":: 2 s after FOne.Hide, FTwo still open: Main is back = " & (AtomicAdd(OneBack, 0) = 1)
    FTwo.Hide
    J.Wait
    Pause 300
    Note ":: after FTwo.Hide: Main is back = " & (AtomicAdd(OneBack, 0) = 1)
    Unload FOne
    TkDone
End Sub
