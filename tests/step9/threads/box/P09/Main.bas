Attribute VB_Name = "Main"
Option Explicit
Public Turns As Long, Quit As Long
Sub Main()
    TkStart "P09", 60
    FMain.Show
    CallNew User()
End Sub
Sub Work()
    Dim i As Long
    Do While AtomicAdd(Quit, 0) = 0
        i = i + 1
        FMain.mnuTwo.Checked = Not FMain.mnuTwo.Checked
        FMain.mnuTwo.Caption = "Two " & i
        FMain.mnuItem(0).Enabled = (i Mod 2 = 0)
        Load FMain.mnuItem(1): FMain.mnuItem(1).Caption = "Loaded " & i
        FMain.Caption = "P09 menus " & i
        Unload FMain.mnuItem(1)
        AtomicAdd Turns, 1
        Pause 10
    Loop
End Sub
Sub Moving(ByVal What As String)
    Dim T As Long
    T = AtomicAdd(Turns, 0): Pause 400
    Check AtomicAdd(Turns, 0) - T > 5, "the worker goes on while " & What & ": " & AtomicAdd(Turns, 0) - T
End Sub
Sub User()
    Dim J As Thread, i As Long, H As LongPtr, P As LongPtr
    WaitForm "P09 menus": Pause 300
    H = FMain.hWnd: P = FMain.picA.hWnd
    Click P, 200, 30                        ' the form is in front
    Set J = CallNew Work()
    For i = 1 To 6
        Stage "menu " & i
        Key 70, kAlt                        ' Alt+F
        Moving "the menu is open"
        Key 79: Pause 250
    Next i
    CheckIs FMain.Ones, 6, "choices of One"
    For i = 1 To 6
        Stage "popup " & i
        Click P, 30, 20, 2
        Moving "the pop-up menu is open"
        Key kDown: Pause 100: Key kEnter: Pause 250
    Next i
    CheckIs FMain.Pops, 6, "choices in the pop-up menu"
    CheckIs FMain.PopBack, 6, "PopupMenu came back"
    AtomicExchange Quit, 1: J.Wait
    CheckIs FMain.mnuItem.Count, 1, "menu items left"
    Unload FMain
    TkDone
End Sub
