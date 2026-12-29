Attribute VB_Name = "HandsMain"
' UserDocuments with the mouse and the keyboard.
Option Explicit

Private Sub Gone(ByVal File As String)
    If Dir$(App.Path & "/" & File) <> "" Then Kill App.Path & "/" & File
End Sub

Private Function Place() As String
    Place = FirstDoc.ViewportLeft & " " & FirstDoc.ViewportTop
End Function

Sub Main()
    Dim w As Object, f As Integer
    Quiet = True
    Gone "Hands.txt": Gone "FirstDoc.vbd": Gone "SecondDoc.vbd"
    FirstDoc.Show
    Set w = FirstDoc.Parent
    Set Window = w
    InFront
    Settle 1
    ' ---- the scroll bars
    Click 328, 232
    Check "arrow down", Place, "0 300"
    Click 328, 215
    Check "below the thumb", Place, "0 2400"
    Click 328, 8
    Check "arrow up", Place, "0 2100"
    Click 312, 248
    Check "arrow right", Place, "225 2100"
    FirstDoc.SetViewport 0, 0
    FirstDoc.Scrolls = 0
    Check "it goes with the thumb", Val(Drag(40, 90, 248)) > 2 And FirstDoc.ViewportLeft > 600, True
    FirstDoc.SetViewport 0, 0
    FirstDoc.ContinuousScroll = False
    FirstDoc.Scrolls = 0
    Check "ContinuousScroll off: held", Drag(40, 90, 248), "0 0"
    Check "and let go", FirstDoc.Scrolls & " " & (FirstDoc.ViewportLeft > 600), "1 True"
    FirstDoc.SetViewport 0, 0
    Go 200, 150: Settle 0.1: Wheel
    Check "the wheel", Place, "0 900"
    FirstDoc.SetViewport 0, 0
    ' ---- its controls, and to another document
    Click 60, 25
    Keys "{HOME}typed "
    Check "typing", FirstDoc.Note, "typed new"
    Keys "{TAB}"
    Check "Tab", FirstDoc.Focus, "cmdGo"
    Click 80, 70
    Check "the button goes there", w.Caption, "SecondDoc"
    Settle 1.5
    Keys " "
    Check "Space on Go back", w.Caption & " " & FirstDoc.Focus, "FirstDoc cmdGo"
    Keys "%{RIGHT}"
    Check "Alt+Right", w.Caption, "SecondDoc"
    Keys "%{RIGHT}"
    Check "no further", w.Caption, "SecondDoc"
    Keys "%{LEFT}"
    Check "Alt+Left", w.Caption, "FirstDoc"
    Click 102, 14
    Check "Forward", w.Caption, "SecondDoc"
    Click 32, 14
    Check "Back", w.Caption, "FirstDoc"
    Keys "x"
    Check "the focus is in the document", FirstDoc.Focus, "cmdGo"
    Keys "%s"
    Check "Alt+S", w.Caption, "SecondDoc"
    ' ---- its menus are the window's
    Keys "^b"
    Check "Ctrl+B", w.Caption, "FirstDoc"
    Keys "%{RIGHT}"
    Quiet = False
    FirstDoc.KeysLater "b"                         ' (the program waits while a menu is open)
    Click 14, -10
    Quiet = True
    Order "the menu", "Second menu Go, Second menu Back, Second Hide, First Show"
    Check "Back in the menu", w.Caption, "FirstDoc"
    Keys "%{RIGHT}"
    FirstDoc.KeysLater "m"
    Click 200, 170
    Check "PopupMenu", SecondDoc.IsMore, True
    Keys "%{LEFT}"
    ' ---- modal
    Quiet = False
    ThirdDoc.Mark = "modal"
    ThirdDoc.EndSoon
    ThirdDoc.Show vbModal, w
    Tell "after Show"
    Quiet = True
    Order "modal", "Third Initialize, Third Show, the time is up, Third Terminate, after Show"
    ' ---- it cannot be saved: the file is another program's
    Gone "FirstDoc.vbd"
    f = FreeFile
    Open App.Path & "/FirstDoc.vbd" For Output As #f
    Print #f, "of VB6"
    Close #f
    FirstDoc.Note = "changed"
    FirstDoc.KeysLater "{RIGHT}{ENTER}"
    Unload w
    Settle 0.5
    Check "No keeps it open", Forms.Count & " " & FirstDoc.Note, "1 changed"
    FirstDoc.KeysLater "{ENTER}"
    Unload w
    Settle 0.5
    Check "Yes closes it", Forms.Count, 0
    Check "the file is as it was", FileLen(App.Path & "/FirstDoc.vbd") < 10, True
    Finish
End Sub
