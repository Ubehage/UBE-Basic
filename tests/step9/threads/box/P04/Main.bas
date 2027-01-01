Attribute VB_Name = "Main"
Option Explicit
Public OneBack As Long, TwoBack As Long
Sub Main()
    TkStart "P04", 60
    FMain.Show
    CallNew User()
    FOne.Show vbModal                     ' (a)
    AtomicExchange OneBack, 1
    Stage "main after a"
    Do While AtomicAdd(OneBack, 0) = 1: DoEvents: Loop
    FOne.Show vbModal                     ' (b)
    AtomicExchange OneBack, 1
    Stage "main after b"
End Sub
Sub Second()
    FTwo.Show vbModal
    Unload FTwo                           ' (a thread lives while a form of its is loaded, also a hidden one)
    AtomicExchange TwoBack, 1
End Sub
Function WaitFor(ByRef What As Long, ByVal Ms As Long) As Boolean
    Dim T As Double
    T = Timer
    Do While (Timer - T) * 1000 < Ms
        If AtomicAdd(What, 0) = 1 Then WaitFor = True: Exit Function
        Pause 10
    Loop
End Function
Sub User()
    Dim J As Thread
    Check WaitForm("P04 dialog of Main"), "dialog one is there"
    Pause 200
    Stage "a"
    Set J = CallNew Second()
    Check WaitForm("P04 dialog of worker"), "dialog two is there"
    Pause 300
    FOne.lblOne.Caption = "changed while both are open"
    Click FTwo.cmdTwo.hWnd, 40, 12
    Check WaitFor(TwoBack, 3000), "a: the worker goes on when its dialog is closed"
    Check AtomicAdd(OneBack, 0) = 0, "a: Main still waits"
    J.Wait
    Click FOne.cmdOne.hWnd, 40, 12
    Check WaitFor(OneBack, 3000), "a: Main goes on when its dialog is closed"
    ' b
    Stage "b"
    AtomicExchange TwoBack, 0: AtomicExchange OneBack, 0
    Check WaitForm("P04 dialog of Main"), "b: dialog one is there"
    Set J = CallNew Second()
    Check WaitForm("P04 dialog of worker"), "b: dialog two is there"
    Pause 200
    FOne.Hide
    Check WaitFor(OneBack, 2000), "b: Main goes on when its dialog is hidden while the worker's is open"
    Check AtomicAdd(TwoBack, 0) = 0, "b: the worker still waits"
    Click FTwo.cmdTwo.hWnd, 40, 12
    Check WaitFor(TwoBack, 3000), "b: the worker goes on"
    Check WaitFor(OneBack, 3000), "b: Main is back at the end"
    J.Wait
    Unload FOne: Unload FTwo: Unload FMain
    CheckIs Forms.Count, 0, "forms left"
    TkDone
End Sub
