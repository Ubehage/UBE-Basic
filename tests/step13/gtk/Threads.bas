Attribute VB_Name = "Threads"
' Forms that GTK draws, used by several threads (compiler/DESIGN.md "Forms and threads" and "Controls drawn by GTK"). Threads.exe writes threads.txt, which must end
' with "wrong 0"; "own": the first form is a worker's, so GTK's thread is one of the library's; "show": a form of Main that a worker changes, for a picture.
Option Explicit
#If Win32 Then
Private Declare Function gtk_window_get_toplevels Lib "gtk-4-1.dll" () As LongPtr
Private Declare Function g_list_model_get_item Lib "gio-2.0-0.dll" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_frame_clock Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "gtk-4-1.dll" (ByVal w As LongPtr) As LongLong
Private Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal f As Long, ByVal x As Long, ByVal y As Long, ByVal d As Long, ByVal e As LongPtr)
#Else
Private Declare Function gtk_window_get_toplevels Lib "libgtk-4.so.1" () As LongPtr
Private Declare Function g_list_model_get_item Lib "libgio-2.0.so.0" (ByVal m As LongPtr, ByVal i As Long) As LongPtr
Private Declare Function gtk_widget_get_frame_clock Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongPtr
Private Declare Function gdk_frame_clock_get_frame_counter Lib "libgtk-4.so.1" (ByVal w As LongPtr) As LongLong
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal d As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private mD As LongPtr

Private Sub SetCursorPos(ByVal x As Long, ByVal y As Long)
    If mD = 0 Then mD = XOpenDisplay(0)
    XTestFakeMotionEvent mD, -1, x, y, 0
    XFlush mD
End Sub
Private Sub mouse_event(ByVal f As Long, ByVal x As Long, ByVal y As Long, ByVal d As Long, ByVal e As LongPtr)
    XTestFakeButtonEvent mD, 1, IIf(f = 2, 1, 0), 0
    XFlush mD
End Sub
#End If

Public Gate As New Collection
Public LoadThread As Long, EventThread As Long, OwnThread As Long, TickThread As Long, Ticks As Long
Private mMain As Long, mPhase As Long, mGood As Long, mBad As Long, mDone As Long, mOver As Long, mUses As Long
Private mMutex As New Mutex
Private mX As Long, mY As Long   ' where the mouse goes
Private mAt(0 To 6) As Long       ' where each thread is, for Watches

Public Sub Say(ByVal Text As String)
    SyncLock Gate
        Open "threads.txt" For Append As #1
        Print #1, Text
        Close #1
    End SyncLock
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock Gate
        If CStr(Got) = CStr(Wanted) Then
            mGood = mGood + 1
        Else
            mBad = mBad + 1
            Say "WRONG " & What & ": " & Got & " and not " & Wanted
        End If
    End SyncLock
End Sub

Private Sub Spend(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: Loop
End Sub

Private Sub Turn(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: DoEvents: Loop
End Sub

Private Function Frames() As LongLong
    Frames = gdk_frame_clock_get_frame_counter(gtk_widget_get_frame_clock(g_list_model_get_item(gtk_window_get_toplevels(), 0)))
End Function

' ---- a form used by a thread that has not made it. Home: the thread that has the windows

Public Sub Uses(ByVal Home As Long)
    Dim o As Object, c As GtkControl, n As Long, b As Long, me_ As Long, x As Single
    me_ = App.ThreadID
    GThreads.Text1.Text = "worker"
    Check "text", GThreads.Text1.Text, "worker"
    Check "Change's thread", EventThread, Home
    b = 5
    Check "own function", GThreads.Sum(1, b), 7
    Check "its ByRef", b, 6
    Check "its thread", OwnThread, me_
    Check "its label", GThreads.Label1.Caption, "sum 7"
    On Error Resume Next
    GThreads.List1.ListIndex = 5000
    Check "error", Err.Number, 380
    Check "its text", Err.Description <> "", True
    Err.Clear
    Set o = GThreads.Controls("Nobody")
    Check "error of Controls", Err.Number, 730
    Err.Clear
    On Error GoTo 0
    For Each c In GThreads.Controls: n = n + 1: Next
    Check "For Each over Controls", n, 12
    Check "Controls.Count", GThreads.Controls.Count, 12
    n = 0
    For Each o In Forms: n = n + 1: Next
    Check "For Each over Forms", n, Forms.Count
    Set o = GThreads
    o.Caption = "late"
    Check "late binding", o.Caption, "late"
    CallByName GThreads.Text1, "Text", VbLet, "by name"
    Check "CallByName", CallByName(GThreads.Text1, "Text", VbGet), "by name"
    Set c = GThreads.Text1
    c.Move 300, 750, 2400, 500
    Check "Move", c.Left & " " & c.Top & " " & c.Width, "300 750 2400"
    GThreads.List1.Clear
    For n = 1 To 200: GThreads.List1.AddItem "item " & n: Next
    Check "ListCount", GThreads.List1.ListCount, 200
    GThreads.List1.ListIndex = 7
    Check "List1", GThreads.List1.Text, "item 8"
    Load GThreads.Command1(1)
    GThreads.Command1(1).Top = 2000: GThreads.Command1(1).Caption = "One": GThreads.Command1(1).Visible = True
    Check "control array", GThreads.Command1.Count & GThreads.Command1(1).Caption, "2One"
    Unload GThreads.Command1(1)
    Check "array after Unload", GThreads.Command1.Count, 1
    Set o = GThreads.Controls.Add("VB.GtkCheckBox", "Added")
    o.Move 2000, 1400, 900, 400: o.Caption = "New": o.Visible = True
    Check "Controls.Add", GThreads.Controls("Added").Caption, "New"
    GThreads.Controls.Remove "Added"
    GThreads.mnuOne.Caption = "&Uno"
    Check "menu", GThreads.mnuOne.Caption, "&Uno"
    GThreads.Text1.Font.Bold = True
    Check "font", GThreads.Text1.FontBold, True
    GThreads.Pic.Line (0, 0)-(600, 600), vbRed, BF
    Check "Line and Point", GThreads.Pic.Point(300, 300), vbRed
    x = GThreads.ScaleX(1, vbInches, vbTwips)
    Check "ScaleX", CLng(x), 1440
    Check "Screen", Screen.Width > 0, True
    Check "DoEvents of another thread", DoEvents() >= 0, True
    ' a form of the other set stands beside it
    FPlain.Show
    FPlain.Text1.Text = "plain"
    Check "a form of the other set", FPlain.Text1.Text & Forms.Count, "plain2"
    Unload FPlain
End Sub

' ---- forms of its own

Public Sub Makes(ByVal Number As Long)
    Dim f As GSmall, i As Long, n As Long
    For i = 1 To 10
        mAt(Number) = i * 100
        Set f = New GSmall
        f.Caption = "thread " & App.ThreadID
        f.Show
        For n = 1 To 20
            mAt(Number) = i * 100 + n
            f.Text1.Text = "text " & n
            If f.Text1.Text <> "text " & n Then Check "text of my own form", f.Text1.Text, "text " & n
        Next
        If f.Changes <> 20 Then Check "its events", f.Changes, 20
        mAt(Number) = i * 100 + 50
        Unload f
        Set f = Nothing
    Next
    mAt(Number) = 0
    AtomicAdd mDone, 1
End Sub

' ---- waiting

Public Sub InLock()
    SyncLock Gate
        GThreads.Text1.Text = "in lock " & GThreads.Changes
        GThreads.Caption = "in lock"
    End SyncLock
End Sub

Public Sub HoldsLock()
    SyncLock Gate
        mPhase = 1
        Spend 0.05
        GThreads.Caption = "holder"
    End SyncLock
End Sub

Public Sub HoldsMutex()
    mMutex.Enter
    mPhase = 1
    Spend 0.2
    GThreads.Caption = "mutex"
    mMutex.Leave
End Sub

Public Sub Modal()
    Dim f As New GSmall
    f.CloseAt = 5
    f.Show vbModal
    Check "after the modal form", Forms.Count, 1
End Sub

Public Sub WhileModal()
    Dim i As Long
    Do Until Forms.Count = 2: Loop
    For i = 1 To 50: GThreads.Label1.Caption = "modal " & i: Next
    Check "label under a modal form", GThreads.Label1.Caption, "modal 50"
    GSmall.CloseAt = 1
End Sub

Private Sub Locks(ByVal Rounds As Long)
    Dim t As Thread, u As Thread, i As Long, was As Long
    was = mBad
    For i = 1 To Rounds
        Set t = CallNew InLock: t.Wait
        mPhase = 0
        Set t = CallNew HoldsLock
        Do Until mPhase = 1: Loop
        SyncLock Gate
            If GThreads.Caption <> "holder" Then Check "caption by who had the lock", GThreads.Caption, "holder"
        End SyncLock
        t.Wait
        mPhase = 0
        Set t = CallNew HoldsMutex
        Do Until mPhase = 1: Loop
        Set u = CallNew InLock
        mAt(0) = i
        If i = 1 Then Check "TryEnter in time", mMutex.TryEnter(50), False
        mMutex.Enter
        mMutex.Leave
        u.Wait
        t.Wait
        Set t = CallNew Modal: t.Wait
        Set t = CallNew WhileModal
        GSmall.CloseAt = 0
        GSmall.Show vbModal
        t.Wait
    Next
    Check "locks", mBad - was, 0
End Sub

' ---- the thread of the windows waits: they are drawn, but clicks and timers come after it

Public Sub Steps()
    Dim i As Long
    For i = 1 To 50
        GThreads.Label1.Caption = "step " & i
        Sleeps 0.02
    Next
End Sub

Public Sub Paints()
    Steps
    SetCursorPos GThreads.Left / Screen.TwipsPerPixelX + 60, mPhase
    Sleeps 0.2
    mouse_event 2, 0, 0, 0, 0
    Sleeps 0.1
    mouse_event 4, 0, 0, 0, 0
    Sleeps 0.3
End Sub

Private Sub Sleeps(ByVal Seconds As Double)
    Spend Seconds
End Sub

Private Sub Waits()
    Dim t As Thread, n As LongLong, k As Long
    ' (the only thing that happens at first: nothing else keeps GTK going)
    Turn 0.3
    n = Frames()
    Set t = CallNew Steps
    t.Wait
    Check "frames during a wait without anything else", Frames() - n > 10, True
    GThreads.ZOrder
    Turn 0.5
    ' (Command1, on the screen: below the title and the menu bar)
    mPhase = (GThreads.Top + GThreads.Height - GThreads.ScaleHeight + GThreads.Command1(0).Top + 250) / Screen.TwipsPerPixelY
    GThreads.Clock.Enabled = True
    Turn 0.3
    Check "the timer runs", Ticks > 2, True
    n = Frames(): k = Ticks: GThreads.Clicks = 0
    Set t = CallNew Paints
    t.Wait
    n = Frames() - n
    Check "frames during the wait", n > 15, True
    Check "ticks during the wait", Ticks - k, 0
    Check "clicks during the wait", GThreads.Clicks, 0
    Turn 0.04
    Check "a tick right after it", Ticks - k > 0, True
    For k = 1 To 20
        If GThreads.Clicks > 0 Then Exit For
        Turn 0.1
    Next
    Check "the click after it", GThreads.Clicks, 1
    GThreads.Clock.Enabled = False
End Sub

' A menu or list is open when the wait begins, and the user chooses in it: the menu's Click and the list's come after the wait.
Public Sub Presses(ByVal Keys As String)
    Dim i As Long
    Sleeps 0.3
    For i = 1 To Len(Keys)
        If Mid$(Keys, i, 1) = "m" Then
            SetCursorPos mX, mY: Sleeps 0.1
            SetCursorPos mX + 3, mY: Sleeps 0.1
            mouse_event 2, 0, 0, 0, 0: Sleeps 0.05
            mouse_event 4, 0, 0, 0, 0
        Else
            SendKeys Choose(InStr("derc", Mid$(Keys, i, 1)), "{DOWN}", "{ENTER}", "{RIGHT}", "{ESC}")
        End If
        Sleeps 0.2
    Next
    Sleeps 0.3
End Sub

Private Sub Menu(ByVal What As String, ByVal Opens As String, ByVal Keys As String, ByVal Wanted As String)
    Dim t As Thread, k As Long
    SendKeys Opens, True
    Turn 0.6
    GThreads.Chosen = ""
    Set t = CallNew Presses(Keys)
    t.Wait
    Check What & " during the wait", GThreads.Chosen, ""
    For k = 1 To 20
        Turn 0.1
        If GThreads.Chosen = Wanted Then Exit For
    Next
    Check What & " after it", GThreads.Chosen, Wanted
    SendKeys "{ESC}", True: SendKeys "{ESC}", True
    SetCursorPos 1000, 700
    Turn 0.3
End Sub

Private Sub Menus()
    Dim i As Long
    SetCursorPos 1000, 700                                 ' (on an item it would open the menu of that)
    GThreads.Combo1.Clear
    For i = 1 To 5: GThreads.Combo1.AddItem "line " & i: Next
    GThreads.Combo1.ListIndex = 0
    GThreads.Text1.SetFocus
    Turn 0.3
    Menu "an item", "%a", "e", "item "
    Menu "a menu in it", "%a", "dr", "under "
    Menu "an item of that", "%a", "dre", "under deep "
    ' (the mouse: GTK gives the menu's window its presses at once, but the keys to the form's)
    mX = GThreads.Left / Screen.TwipsPerPixelX + 70
    mY = (GThreads.Top + GThreads.Height - GThreads.ScaleHeight) / Screen.TwipsPerPixelY + 24
    Menu "an item, by the mouse", "%a", "m", "item "
    mY = mY + 28
    Menu "a menu in it, by the mouse", "%a", "m", "under "
    Menu "none", "%a", "c", ""
    GThreads.Combo1.SetFocus
    Menu "an open list", "{F4}", "de", "combo 1 "
    mX = (GThreads.Left + GThreads.Combo1.Left) / Screen.TwipsPerPixelX + 40
    mY = (GThreads.Top + GThreads.Height - GThreads.ScaleHeight + GThreads.Combo1.Top + GThreads.Combo1.Height) / Screen.TwipsPerPixelY + 58
    Menu "an open list, by the mouse", "{F4}", "m", "combo 2 "
    GThreads.Text1.SetFocus
End Sub

' ---- four threads without a pause

Public Sub Hammer()
    Dim began As Double, s As String
    began = Timer
    Do While AtomicAdd(mOver, 0) = 0 And Timer - began < 5
        s = GThreads.Text1.Tag
        AtomicAdd mUses, 1
    Loop
End Sub

Private Sub Fair()
    Dim t(1 To 4) As Thread, i As Long, n As Long, began As Double, f As LongLong
    For i = 1 To 4: Set t(i) = CallNew Hammer: Next
    began = Timer
    Do: DoEvents: n = n + 1: Loop Until Timer - began >= 2
    Check "rounds of DoEvents", IIf(n >= 50 And Timer - began < 4, "many", n & " in " & Format$(Timer - began, "0.0") & " s"), "many"
    f = Frames(): Ticks = 0: n = 0
    GThreads.Clock.Enabled = True
    began = Timer
    Do: DoEvents: n = n + 1: GThreads.Label1.Caption = CStr(n): Loop Until Timer - began >= 2
    Check "ticks meanwhile", Ticks >= 10, True
    Check "frames meanwhile", Frames() - f >= 10, True
    GThreads.Clock.Enabled = False
    GSmall.CloseAt = 20
    GSmall.Show vbModal
    Check "the modal form closed itself", Timer - began < 6, True
    AtomicAdd mOver, 1
    For i = 1 To 4: t(i).Wait: Next
    Check "uses", mUses > 200, True
End Sub

' ---- the ends

' Says where all are when nothing has moved for 10 seconds, and ends the program.
Public Sub Watches()
    Dim i As Long, s As String, was As String, since As Double
    since = Timer
    Do Until mAt(0) = -1
        Spend 0.1
        s = mGood & " " & mBad & ":"
        For i = 0 To 6: s = s & " " & mAt(i): Next
        If s <> was Then was = s: since = Timer
        If Timer - since > 10 Then Say "WRONG it hangs, at " & s: Say "wrong 1": End
    Loop
End Sub

Public Sub First()
    Ticks = 0
    GSmall.Show
    Check "the first form's thread is a third one", LoadThread <> mMain And LoadThread <> App.ThreadID, True
    Spend 1
    Check "it lives while all compute", Ticks > 10, True
    Unload GSmall
    Check "Forms.Count after Unload", Forms.Count, 0
End Sub

Public Sub Last()
    Spend 0.5
    GSmall.CloseAt = 10
    GSmall.Show
    Do While Forms.Count > 0: Loop
    Check "ticks of a form after Main has ended", TickThread, LoadThread
    mAt(0) = -1
    Say "good " & mGood & ", wrong " & mBad
End Sub

Public Sub Shows()
    Dim i As Long
    Do While Forms.Count > 0 And i < 5000
        i = i + 1
        GThreads.Label1.Caption = "a worker's " & i
        If i <= 20 Then GThreads.List1.AddItem "from thread 2, " & i
        If i <= 20 Then GThreads.Pic.Line (0, i * 50)-(2400, 1100 - i * 50), QBColor(i Mod 15)
        Sleeps 0.01
        If i = 700 Then Unload GThreads: Exit Do
    Loop
End Sub

Sub Main()
    Dim t As Thread, w As Thread, u(1 To 6) As Thread, i As Long, home As Long
    Open "threads.txt" For Output As #1
    Close #1
    mMain = App.ThreadID
    Set w = CallNew Watches
    If Command$ = "show" Then
        mAt(0) = -1
        GThreads.Show
        Set t = CallNew Shows
        t.Wait
        Exit Sub
    End If
    If Command$ = "menus" Then
        GThreads.Show: Turn 0.5: Menus: mAt(0) = -1: Unload GThreads: Say "good " & mGood & ", wrong " & mBad
        Exit Sub
    End If
    If Command$ = "own" Then
        Set t = CallNew First
        Spend 0.5
        t.Wait
        home = LoadThread
        GThreads.Show
        Check "GTK stays on its thread", LoadThread, home
        Say "a worker's form was first"
    Else
        GThreads.Show
        home = mMain
        Check "Load's thread", LoadThread, home
    End If
    Set t = CallNew Uses(home): t.Wait
    Set t = CallNew Uses(home)
    Do While t.Running: DoEvents: Loop
    t.Wait
    Uses home
    Say "uses"
    For i = 1 To 6: Set u(i) = CallNew Makes(i): Next
    For i = 1 To 6: u(i).Wait: Next
    Check "all six", mDone, 6
    Check "Forms.Count", Forms.Count, 1
    Say "forms of threads"
    Locks IIf(Command$ = "repeat", 100, 5)
    Say "locks"
    If home = mMain Then Waits: Say "waits": Menus: Say "menus": Fair: Say "fair"
    Unload GThreads
    Set t = CallNew Last
    Say "Main ends"
End Sub
