Attribute VB_Name = "Main"
Option Explicit
Public MainID As Long
Sub Main()
    TkStart "P03", 60
    MainID = App.ThreadID
    FMain.Show
    CallNew Boss()
End Sub
Function Work(ByVal No As Long) As Long
    Dim F As FWork, i As Long
    Set F = New FWork: F.Want = App.ThreadID
    F.Caption = "work " & No
    F.Move 300 + (No Mod 4) * 3500, 2500 + (No \ 4) * 2600
    F.Show
    For i = 1 To 40
        F.lblNo.Caption = No & "/" & i
        F.txtNo.Text = No * 1000 + i
        If F.lblNo.Caption <> No & "/" & i Then Check False, "label of " & No & " is " & F.lblNo.Caption
        If F.txtNo.Text <> CStr(No * 1000 + i) Then Check False, "text of " & No & " is " & F.txtNo.Text
    Next i
    F.chkNo.Value = 1
    CheckIs F.chkNo.Value, 1, "check box"
    CheckIs F.Changes, 40, "Change events"
    CheckIs F.Loads, 1, "loads"
    Unload F
    Work = No
End Function
Sub Boss()
    Dim J(0 To 7) As Thread, R As Long, i As Long
    WaitForm "P03 owner"
    For R = 1 To 3
        Stage "round " & R
        For i = 0 To 7: Set J(i) = CallNew Work(i): Next i
        For i = 0 To 7: J(i).Wait: CheckIs J(i).Result, i, "result": Next i
        CheckIs Forms.Count, 1, "forms left"
    Next R
    Unload FMain
    TkDone
End Sub
