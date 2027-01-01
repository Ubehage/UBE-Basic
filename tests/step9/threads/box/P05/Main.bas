Attribute VB_Name = "Main"
Option Explicit
Public Left1 As Long, Loads As Long, Unloads As Long, Changes As Long, Quit As Long, E364 As Long, Calls As Long
Sub Main()
    TkStart "P05", 60
    FMain.Show
    CallNew User()
End Sub
Sub Work(ByVal No As Long)
    Dim n As Long, S As String
    On Error GoTo Bad
    Do While AtomicAdd(Quit, 0) = 0
        n = n + 1
        Select Case n Mod 5
            Case 0: FMain.lblA.Caption = No & ":" & n
            Case 1: FMain.txtA.Text = n
            Case 2: S = FMain.txtA.Text
            Case 3: FMain.lstA.AddItem n
            Case 4: FMain.lstA.Clear
        End Select
        AtomicAdd Calls, 1
        DoEvents                          ' (who calls a member after the form was closed has loaded it, and gets its events)
    Loop
    AtomicAdd Left1, 1
    Exit Sub
Bad:
    If Err.Number = 364 Then
        AtomicAdd E364, 1
    Else
        Check False, "error " & Err.Number & " " & Err.Description & " at n mod 5 = " & n Mod 5
    End If
    Resume Next
End Sub
Sub User()
    Dim J(1 To 4) As Thread, i As Long, R As Long, U As Long, T As Double
    For i = 1 To 4: Set J(i) = CallNew Work(i): Next i
    For R = 1 To 10
        Stage "round " & R
        FMain.Show
        Check WaitForm("P05 closed under use"), "shown"
        Pause 200
        U = AtomicAdd(Unloads, 0)
        Click FMain.lblA.Parent.hWnd, 5, 5
        Key kF4, kAlt
        T = Timer
        Do While AtomicAdd(Unloads, 0) = U And Timer - T < 5: Pause 10: Loop
        Check AtomicAdd(Unloads, 0) > U, "Alt+F4 closed it, round " & R
        Pause 100
    Next R
    AtomicExchange Quit, 1
    Do While AtomicAdd(Left1, 0) < 4: Pause 10: Loop
    Unload FMain
    For i = 1 To 4: J(i).Wait: Next i
    Check Loads > 5, "loaded again by the workers: " & Loads
    Note "loads " & Loads & ", unloads " & Unloads & ", 364: " & E364 & ", calls " & Calls
    CheckIs Forms.Count, 0, "forms left"
    TkDone
End Sub
