Attribute VB_Name = "Main"
Option Explicit
Private mObj As Object
Sub Main()
    Dim J As Thread, A As Object, B As Object
    TkStart "M7", 40
    Set A = CreateObject("Srv.Job"): Set B = CreateObject("Srv.Job")
    Note ":: thread of A " & A.Slow(0) & ", thread of B " & B.Slow(0)
    On Error Resume Next
    A.ShowForm: Note ":: A.ShowForm: Err " & Err.Number
    Err.Clear: B.ShowForm: Note ":: B.ShowForm while A's form is loaded: Err " & Err.Number & " " & Err.Description
    Pause 1500
    A.HideForm: B.HideForm
    Set mObj = A
    Err.Clear: Set J = CallNew Shared(): J.Wait: Note ":: module variable: Err " & Err.Number & " " & Err.Description & " result " & J.Result
    Err.Clear: Set J = CallNew Param(A): J.Wait: Note ":: argument: Err " & Err.Number & " " & Err.Description & " result " & J.Result
    Err.Clear: Set mObj = CreateObject("Scripting.Dictionary"): mObj.Add "k", "v"
    Set J = CallNew Dict(): J.Wait: Note ":: Scripting.Dictionary of Main: Err " & Err.Number & " " & Err.Description & " result " & J.Result
    Set A = Nothing: Set B = Nothing: Set mObj = Nothing
    TkDone
End Sub
Function Shared() As Long
    Shared = mObj.Add(7)
End Function
Function Param(ByVal O As Object) As Long
    Param = O.Add(7)
End Function
Function Dict() As String
    Dict = mObj.Item("k")
End Function
