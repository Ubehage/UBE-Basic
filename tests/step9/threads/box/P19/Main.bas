Attribute VB_Name = "Main"
Option Explicit
Private mObj As Object
Sub Main()
    Dim J(1 To 4) As Thread, i As Long, T As Double, A As Object, B As Object
    TkStart "P19", 60
    T = Timer
    For i = 1 To 4: Set J(i) = CallNew Use(i): Next i
    For i = 1 To 4: J(i).Wait: Next i
    T = Timer - T
    Note ":: four calls of 1500 ms took " & Format$(T, "0.00") & " s"
    Check T < 5, "calls overlap in time: " & T
    Check J(1).Result <> J(2).Result And J(2).Result <> J(3).Result And J(3).Result <> J(4).Result, "a server thread each"
    Set A = CreateObject("Srv.Job"): Set B = CreateObject("Srv.Job")
    A.ShowForm
    On Error Resume Next
    B.ShowForm: CheckIs Err.Number, 0, "form on a second thread"
    Err.Clear: A.HideForm: CheckIs Err.Number, 0, "unload"
    B.ShowForm: CheckIs Err.Number, 0, "and again": B.HideForm
    Err.Clear: Set mObj = A: Set J(1) = CallNew Other(): J(1).Wait
    Note ":: object of Main used on another client thread: Err " & Err.Number & " " & Err.Description & ", result " & J(1).Result
    Set A = Nothing: Set B = Nothing: Set mObj = Nothing
    TkDone
End Sub
Function Other() As Long
    Other = mObj.Add(7)
End Function
Function Use(ByVal No As Long) As Long
    Dim O As Object, i As Long
    Set O = CreateObject("Srv.Job")
    CheckIs O.Add(No), 100 + No, "own variable, set by Main of the thread"
    Use = O.Slow(1500)
    For i = 1 To 200: O.Add 1: Next i
    CheckIs O.Add(0), 300 + No, "own variable after 200 calls"
End Function
