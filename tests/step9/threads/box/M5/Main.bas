Attribute VB_Name = "Main"
Option Explicit
Private Quit As Long
Sub Main()
    TkStart "M5", 60
    FMain.Show
    CallNew User()
End Sub
Sub Work(ByVal Kind As Long)
    Dim i As Long
    Do While AtomicAdd(Quit, 0) = 0
        i = i + 1
        Select Case Kind
            Case 0
            Case 1: FMain.mnuTwo.Caption = "Two " & i
            Case 2: FMain.mnuTwo.Checked = Not FMain.mnuTwo.Checked
            Case 3: FMain.mnuTwo.Enabled = Not FMain.mnuTwo.Enabled
            Case 4: Load FMain.mnuItem(1): Pause 10: Unload FMain.mnuItem(1)
        End Select
        Pause 10
    Loop
End Sub
Sub User()
    Dim J As Thread, i As Long, K As Long
    WaitForm "M5 menu and Enter": Pause 300
    Click FMain.hWnd, 200, 80
    For K = 0 To 4
        FMain.Ones = 0: FMain.Others = 0: AtomicExchange Quit, 0
        Set J = CallNew Work(K)
        For i = 1 To 5
            Key 70, kAlt: Pause 400: Key kEnter: Pause 250
        Next i
        Key kEsc: Key kEsc
        Note ":: Alt+F, Enter five times, worker changes " & Choose(K + 1, "nothing", "Caption", "Checked", "Enabled", "number of items") & ": One " & FMain.Ones & ", others " & FMain.Others
        AtomicExchange Quit, 1: J.Wait
    Next K
    Unload FMain: TkDone
End Sub
