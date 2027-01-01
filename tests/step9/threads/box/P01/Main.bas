Attribute VB_Name = "Main"
Option Explicit
Public MainID As Long
Sub Main()
    TkStart "P01", 60
    MainID = App.ThreadID
    FMain.Show
    CallNew User()
End Sub
Sub Fill(ByVal Letter As String)
    Dim i As Long
    For i = 1 To 300
        FMain.lstA.AddItem Letter & Format$(i, "000")
        If i Mod 20 = 0 Then FMain.lstA.ListIndex = FMain.lstA.ListCount - 1
    Next i
End Sub
Sub User()
    Dim A As Thread, B As Thread, i As Long, NA As Long, NB As Long, T As String, Want As String, H1 As LongPtr, H2 As LongPtr
    WaitForm "P01 list"
    Pause 300
    H1 = FMain.cmdHit.hWnd: H2 = FMain.txtIn.hWnd
    Set A = CallNew Fill("a"): Set B = CallNew Fill("b")
    Stage "clicking"
    For i = 1 To 20: Click H1, 40, 12: Next i
    Click H2, 40, 8
    Stage "typing"
    For i = 1 To 3: TypeText "abcdefghij": Want = Want & "abcdefghij": Next i
    A.Wait: B.Wait
    Pause 300
    CheckIs FMain.lstA.ListCount, 600, "items"
    For i = 0 To FMain.lstA.ListCount - 1
        T = FMain.lstA.List(i)
        If Left$(T, 1) = "a" Then
            NA = NA + 1: If Val(Mid$(T, 2)) <> NA Then Check False, "order a at " & i
        Else
            NB = NB + 1: If Val(Mid$(T, 2)) <> NB Then Check False, "order b at " & i
        End If
    Next i
    CheckIs NA, 300, "a": CheckIs NB, 300, "b"
    CheckIs FMain.Hits, 20, "clicks"
    CheckIs FMain.txtIn.Text, Want, "typed text"
    CheckIs FMain.Letters, 30, "KeyPress"
    Unload FMain
    CheckIs Forms.Count, 0, "forms left"
    TkDone
End Sub
