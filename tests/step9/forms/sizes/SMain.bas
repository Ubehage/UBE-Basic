Attribute VB_Name = "SMain"
Option Explicit
' Negative sizes of forms and controls (README.md). Writes sizes.txt.
Private mWide As Single, mHigh As Single, mLeft As Single, mOf As Object

Private Sub Keep(ByVal What As Object)
    Set mOf = What
    mWide = What.Width: mHigh = What.Height: mLeft = What.Left
End Sub

' The error, and whether the thing is where it was.
Private Function Told() As String
    Told = " " & Err.Number
    On Error Resume Next
    Err.Clear
    If mOf.Width <> mWide Or mOf.Height <> mHigh Or mOf.Left <> mLeft Then Told = Told & " changed"
    mOf.Move mLeft, mOf.Top, mWide, mHigh
    If Err.Number = 383 Then Err.Clear: mOf.Move mLeft, mOf.Top, mWide
    Err.Clear
    Keep mOf
End Function

Private Sub Late(ByVal What As Object, ByVal Name As String, ByVal V As Single, ByVal HasHeight As Boolean)
    Dim s As String
    On Error Resume Next
    Keep What
    s = Name & Str$(V) & ":"
    What.Width = V: s = s & " Width" & Told()
    If HasHeight Then What.Height = V: s = s & ", Height" & Told()
    What.Move What.Left + 300, 0, V: s = s & ", Move w" & Told()
    If HasHeight Then What.Move What.Left + 300, 0, mWide, V: s = s & ", Move h" & Told()
    Print #1, s
End Sub

' The same with what the compiler knows of the thing.
Private Sub Early(ByVal V As Single)
    Dim s As String, f As Form, c As Control
    On Error Resume Next
    s = "early" & Str$(V) & ":"
    Keep FMain: FMain.Width = V: s = s & " Form Width" & Told()
    FMain.Height = V: s = s & ", Form Height" & Told()
    FMain.Move 0, 0, V: s = s & ", Form Move" & Told()
    Set f = FMain: f.Width = V: s = s & ", As Form Width" & Told()
    f.Move 0, 0, V: s = s & ", As Form Move" & Told()
    Keep FKid: FKid.Width = V: s = s & ", child Width" & Told()
    FKid.Move 0, 0, V: s = s & ", child Move" & Told()
    Keep FMdi: FMdi.Height = V: s = s & ", MDI Height" & Told()
    FMdi.Move 0, 0, 3000, V: s = s & ", MDI Move" & Told()
    Keep FMain.Text1: FMain.Text1.Width = V: s = s & ", TextBox Width" & Told()
    FMain.Text1.Move 0, 0, V: s = s & ", TextBox Move" & Told()
    Set c = FMain.Text1: c.Width = V: s = s & ", As Control Width" & Told()
    c.Move 0, 0, V: s = s & ", As Control Move" & Told()
    Keep FMain.U1: FMain.U1.Width = V: s = s & ", UserControl Width" & Told()
    FMain.U1.Move 0, 0, V: s = s & ", UserControl Move" & Told()
    s = s & ", its own Width" & FMain.U1.OwnWidth(V) & Told() & ", its own Size" & FMain.U1.OwnSize(V) & Told()
    Print #1, s
End Sub

Sub Main()
    Dim v As Variant, n As Variant, s As String
    Open App.Path & "/sizes.txt" For Output As #1
    FMdi.Show: FKid.Show: FMain.Show
    DoEvents
    For Each v In Array(-0.3, -0.5, -0.6, -1, -5, -8, -100, -40000)
        Late FMain, "Form", v, True
        Late FKid, "MDI child", v, True
        Late FMdi, "MDI form", v, True
        For Each n In Array("Text1", "Command1", "Check1", "Option1", "Label1", "Frame1", "Picture1", "List1", "Combo1", "HScroll1", "VScroll1", "Drive1", "Dir1", "File1", _
                            "Image1", "Shape1", "U1")
            Late FMain.Controls(n), n, v, n <> "Combo1" And n <> "Drive1"
        Next
        Early v
    Next
    On Error Resume Next
    FMain.WindowState = 1
    FMain.Width = -100: s = "minimised: Width " & Err.Number: Err.Clear
    FMain.Move 0, 0, -100: s = s & ", Move " & Err.Number: Err.Clear
    FMain.Width = 3000: s = s & ", Width 3000 " & Err.Number: Err.Clear
    Print #1, s
    FMain.WindowState = 2
    FMain.Width = -100: s = "maximised: Width " & Err.Number: Err.Clear
    FMain.Move 0, 0, -100: s = s & ", Move " & Err.Number: Err.Clear
    FMain.Move 0, 0, 3000: s = s & ", Move 3000 " & Err.Number: Err.Clear
    Print #1, s
    Print #1, "end"
    Close #1
    Unload FMain: Unload FMdi
End Sub
