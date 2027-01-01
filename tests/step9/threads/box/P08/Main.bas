Attribute VB_Name = "Main"
Option Explicit
Sub Main()
    TkStart "P08", 90
    FMain.Show
    CallNew Boss()
End Sub
Sub Work(ByVal No As Long)
    Dim R As Long, i As Long, n As Long
    For R = 1 To 4
        For i = 1 To 40
            n = (No - 1) * 40 + i
            Load FMain.lblA(n)
            With FMain.lblA(n)
                .Move 60 + (n Mod 12) * 640, 60 + (n \ 12) * 300
                .Caption = No & "." & i
                .Visible = True
            End With
        Next i
        For i = 1 To 40
            n = (No - 1) * 40 + i
            If FMain.lblA(n).Caption <> No & "." & i Then Check False, "caption of " & n & " is " & FMain.lblA(n).Caption
            If FMain.lblA(n).Index <> n Then Check False, "index of " & n
        Next i
        For i = 40 To 1 Step -1
            Unload FMain.lblA((No - 1) * 40 + i)
        Next i
    Next R
    On Error Resume Next
    Load FMain.lblA(0): CheckIs Err.Number, 360, "Load of a loaded one"
    Err.Clear: FMain.lblA(No * 1000).Caption = "x": CheckIs Err.Number, 340, "no such element"
    Err.Clear: Unload FMain.lblA(0): CheckIs Err.Number, 362, "Unload of a design time one"
End Sub
Sub Boss()
    Dim J(1 To 4) As Thread, i As Long, L As Object, N As Long
    WaitForm "P08 control array"
    For i = 1 To 4: Set J(i) = CallNew Work(i): Next i
    For i = 1 To 4: J(i).Wait: Next i
    CheckIs FMain.lblA.Count, 1, "elements left": CheckIs FMain.lblA.UBound, 0, "UBound"
    For i = 1 To 5
        Load FMain.cmdA(i): FMain.cmdA(i).Top = 120 + i * 400: FMain.cmdA(i).Caption = i: FMain.cmdA(i).Visible = True
    Next i
    Pause 200
    For i = 1 To 5: Click FMain.cmdA(i).hWnd, 20, 8: Next i
    Pause 200
    CheckIs FMain.Clicks, 15, "clicks on loaded buttons"
    For Each L In FMain.cmdA: N = N + L.Index: Next L
    CheckIs N, 15, "For Each over the array on a worker"
    N = 0
    For Each L In FMain.Controls: N = N + 1: Next L
    CheckIs N, FMain.Controls.Count, "For Each over Controls on a worker"
    Unload FMain
    TkDone
End Sub
