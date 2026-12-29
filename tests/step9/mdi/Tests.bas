Attribute VB_Name = "Tests"
Option Explicit

Private Sub Look(ByVal What As String)
    Dim s As String
    Pump 100
    Got What
    s = "none"
    If Not FFrame.ActiveForm Is Nothing Then s = FFrame.ActiveForm.Tag
    Note "   title [" & TextOf(FFrame.hWnd) & "] caption [" & FFrame.Caption & "] active " & s & ", " & Forms.Count & " forms"
    Tree "   menu"
End Sub

Sub Main()
    Dim a As New FDoc, b As New FDoc, p As StdPicture, c As Object
    OpenReport
    On Error Resume Next
    Load FKeep
    Set Where = FFrame
    FFrame.Show
    Look "the MDI form alone"
    R "ActiveForm Is Nothing", FFrame.ActiveForm Is Nothing
    a.Tag = "a": a.Show
    b.Tag = "b": b.Show
    b.WindowState = vbMaximized
    Look "b maximized"
    ' the bar changes while Windows' buttons are on it
    b.mnuEdit(0).Caption = "&Change"
    Look "another title in b"
    Load b.mnuEdit(1)
    b.mnuEdit(1).Caption = "E&xtra": b.mnuEdit(1).Visible = True
    Look "one more title in b"
    b.mnuEdit(0).Visible = False
    Look "the first one hidden"
    Shot "b maximized, its bar changed"
    Unload b.mnuEdit(1)
    Look "no title left"
    b.mnuEdit(0).Visible = True
    Look "and there again"
    FFrame.mnuFile.Caption = "&Datei"
    Look "the MDI form's own menu changed"
    a.SetFocus
    Look "a active, also maximized"
    b.WindowState = vbNormal
    Look "b.WindowState = 0"
    Unload a
    Look "a unloaded while maximized"
    Shot "b alone"
    Err.Clear
    FAsk.Show vbModal, b
    R "Show vbModal, b", Empty
    Look "after the dialog"
    R "the focus is back on b", Screen.ActiveForm Is b
    b.Hide
    Look "b hidden"
    R "ActiveForm Is Nothing", FFrame.ActiveForm Is Nothing
    b.Show
    Look "b shown again"
    Set p = LoadPicture("rgb24.bmp")
    Set FFrame.Picture = p
    b.WindowState = vbMinimized
    Look "a picture behind, b minimized"
    Shot "the picture"
    FFrame.Arrange vbArrangeIcons
    On Error Resume Next
    Err.Clear: b.Left = 0: R "Left of a minimized one", Err.Number
    b.WindowState = vbNormal
    Err.Clear: Set c = FFrame.Controls.Add("VB.Menu", "x"): R "Controls.Add of a menu", Empty
    Err.Clear: Set c = FFrame.Controls.Add("VB.Label", "x"): R "Controls.Add of a label", Empty
    Err.Clear: Set c = FFrame.Controls.Add("VB.PictureBox", "Side"): R "Controls.Add of a picture box", c.Align
    c.Align = vbAlignLeft: c.Width = 1500: c.Visible = True
    Look "a side bar"
    Shot "with a side bar"
    R "ScaleWidth", FFrame.ScaleWidth
    Unload FFrame
    Look "FFrame loaded again by looking at it"
    Unload FFrame
    CloseReport
    Unload FKeep
End Sub
