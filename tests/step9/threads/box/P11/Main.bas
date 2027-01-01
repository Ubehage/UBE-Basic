Attribute VB_Name = "Main"
Option Explicit
Public MainID As Long, Events As Long, Elsewhere As Long, Ticks As Long, TextChanges As Long
Sub Main()
    TkStart "P11", 60
    MainID = App.ThreadID
    FMain.Show
    CallNew Boss()
End Sub
Sub Work(ByVal No As Long)
    Dim B As Object, i As Long
    Select Case No
        Case 1: Set B = FMain.barA
        Case 2: Set B = FMain.barB
        Case 3: Set B = FMain.barC
    End Select
    For i = 1 To 300
        If No = 1 Then FMain.barA.Value = i Else B.Value = i
        If B.Value <> i Then Check False, "Value of " & No & " is " & B.Value
        If B.Shown <> CStr(i) Then Check False, "text of " & No & " is " & B.Shown
    Next i
    On Error Resume Next
    B.Value = 5000: CheckIs Err.Number, 380, "error of the control's property (late)"
    Err.Clear: FMain.barA.Value = -1: CheckIs Err.Number, 380, "error of the control's property"
End Sub
Sub Boss()
    Dim J(1 To 3) As Thread, i As Long
    WaitForm "P11 user controls"
    For i = 1 To 3: Set J(i) = CallNew Work(i): Next i
    For i = 1 To 3: J(i).Wait: Next i
    CheckIs Events, 900, "Changed events": CheckIs Elsewhere, 0, "Changed events on another thread"
    CheckIs TextChanges, 900, "Change of the text box inside"
    Pause 300
    Check Ticks > 3, "Tick events: " & Ticks
    Unload FMain
    TkDone
End Sub
