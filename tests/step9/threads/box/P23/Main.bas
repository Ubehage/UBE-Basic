Attribute VB_Name = "Main"
Option Explicit
Public Left1 As Long, Clicks As Long, Quit As Long, Ops As Long
Private mGate As New Mutex, F(1 To 3) As New FSub, E1 As Long
Sub Main()
    TkStart "P23", 60
    FMain.Show
    CallNew User()
End Sub
Sub Work(ByVal No As Long)
    Dim K As Long, G As FSub
    Randomize No * 77 + Timer
    On Error GoTo Bad
    Do While AtomicAdd(Quit, 0) = 0
        K = Int(Rnd * 11)
        SyncLock mGate: Set G = F(1 + Int(Rnd * 3)): End SyncLock
        Select Case K
            Case 0: G.Show
            Case 1: Unload G
            Case 2: G.Move 6000 + Rnd * 3000, 600 + Rnd * 6000, 3000 + Rnd * 1500
            Case 3, 4: G.txtA.Text = Rnd
            Case 5: G.Hide
            Case 6: FMain.picA.Print "x";: If Rnd < 0.1 Then FMain.picA.Cls
            Case 7: G.lstA.ListIndex = -1
            Case 8: SyncLock mGate: FMain.txtA.Text = K: End SyncLock
            Case 9: DoEvents
            Case 10: G.WindowState = IIf(Rnd < 0.3, vbMinimized, vbNormal)
        End Select
        AtomicAdd Ops, 1
    Loop
    AtomicAdd Left1, 1
    Exit Sub
Bad:
    Select Case Err.Number
        Case 364, 384, 5: AtomicAdd E1, 1
        Case Else: Check False, "operation " & K & ": error " & Err.Number & " " & Err.Description
    End Select
    Resume Next
End Sub
Sub User()
    Dim J(1 To 6) As Thread, i As Long
    WaitForm "P23 monkey": Pause 200
    For i = 1 To 6: Set J(i) = CallNew Work(i): Next i
    For i = 1 To 40
        Stage "click " & i
        Click FMain.cmdA.hWnd, 20, 10: Pause 200
    Next i
    Stage "stopping"
    AtomicExchange Quit, 1
    Do While AtomicAdd(Left1, 0) < 6: Pause 10: Loop
    For i = 1 To 3: Unload F(i): Next i           ' (their threads live as long as they are loaded)
    For i = 1 To 6: J(i).Wait: Next i
    Note ":: operations " & Ops & ", allowed errors " & E1 & ", clicks " & Clicks
    Check Clicks > 25, "clicks " & Clicks
    Unload FMain
    CheckIs Forms.Count, 0, "forms left"
    TkDone
End Sub
