Attribute VB_Name = "Main"
Option Explicit
Sub Main()
    TkStart "P07", 40
    FMain.Show
    CallNew Work()
End Sub
Sub Lost(ByVal V As Long)
    FMain.Move -1, 0, V
End Sub
Sub LostPic()
    Set FMain.Picture = LoadPicture("no such file.bmp")
End Sub
Sub LostOwn()
    FMain.Fail 777
End Sub
Sub Many(ByVal No As Long)
    Dim i As Long, V As Long
    On Error Resume Next
    For i = 1 To 300
        Err.Clear
        Select Case (i + No) Mod 3
            Case 0: FMain.WindowState = 7: V = 380
            Case 1: FMain.vscA.LargeChange = -5: V = 380
            Case 2: FMain.ZOrder 9: V = 5
        End Select
        If Err.Number <> V Then Check False, "case " & (i + No) Mod 3 & ": error " & Err.Number & ", expected " & V
    Next i
End Sub
Sub Work()
    Dim J As Thread, K(1 To 4) As Thread, i As Long
    WaitForm "P07 errors"
    On Error Resume Next
    FMain.WindowState = 5
    CheckIs Err.Number, 380, "WindowState=5": CheckIs Err.Description, "Invalid property value", "its text"
    Err.Clear: FMain.ZOrder 9: CheckIs Err.Number, 5, "ZOrder 9"
    Err.Clear: FMain.Fail 4321: CheckIs Err.Number, 4321, "own error in a form's procedure"
    CheckIs Err.Description, "own error 4321", "its text"
    Err.Clear: i = FMain.Oops: CheckIs Err.Number, 11, "division in a property of the form"
    Err.Clear: FMain.txtA.Text = "bad": CheckIs Err.Number, 0, "error handled in the event"
    CheckIs FMain.Caught, 1234, "caught by the event"
    Err.Clear: Set J = CallNew Lost(-5000): J.Wait: CheckIs Err.Number, 380, "Wait: Move with negative width"
    Err.Clear: Set J = CallNew LostPic(): J.Wait: CheckIs Err.Number, 53, "Wait: LoadPicture of no file"
    Err.Clear: Set J = CallNew LostOwn(): J.Wait: CheckIs Err.Number, 777, "Wait: own error"
    CheckIs Err.Source, "FMain", "its source"
    Err.Clear
    For i = 1 To 4: Set K(i) = CallNew Many(i): Next i
    For i = 1 To 4: K(i).Wait: Next i
    CheckIs Err.Number, 0, "after the four"
    Unload FMain
    TkDone
End Sub
