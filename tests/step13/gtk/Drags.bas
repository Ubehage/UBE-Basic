Attribute VB_Name = "Drags"
' OLE drag and drop: between controls of GTK, with a form of UBE's own in the same program, and with a second program that has either set. A third copy of
' the program moves the real mouse. Drags.exe writes drags.txt (expected-drags.txt); "mark" and "frame" stop where something would be dropped, for a picture.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As LongPtr)
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Any) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Key As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
#End If
Private mFile As Integer
Private mOther As Boolean         ' this is the second program
Private mOver As String, mFed As String
Public PushDrags As Boolean       ' the button is a source too
Private mLast As String
Private mAnswer As Long           ' the effect that Target gives; -1: it leaves it
Private mAtX(0 To 1) As Long, mAtY(0 To 1) As Long      ' the area of the two windows on the screen, in pixels

' (the second program: what it says is asked for after each step)
Public Sub Tell(ByVal Text As String)
    Dim n As Integer
    If mOther Then
        n = FreeFile
        Open "drags-other.txt" For Append As #n
        Print #n, Text
        Close #n
    ElseIf mFile <> 0 Then
        Print #mFile, Text
    End If
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

' ---- what the forms say

Public Sub StartOf(ByVal D As DataObject, ByRef Allowed As Long)
    Tell "Source OLEStartDrag"
    Allowed = 3
    Select Case Kind()
    Case 0: D.SetData "Gr" & ChrW$(252) & "n " & ChrW$(1046), vbCFText
    Case 1: D.SetData , vbCFText
    Case 2: D.SetData , vbCFFiles: D.Files.Add "/a b/c.txt": D.Files.Add "/d.txt"
    Case 3: D.SetData GDrags.Pic1.Picture
    End Select
End Sub

' (how often these come depends on the time: only that they came, with what)
Public Sub Feed(ByVal Effect As Long, ByRef DefaultCursors As Boolean)
    If InStr(mFed, CStr(Effect)) = 0 Then mFed = mFed & " " & Effect
End Sub

Public Sub Over(ByVal D As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single, ByVal State As Integer)
    Dim s As String
    s = " (" & State & ":" & Button & Shift & IIf(State = 1, "", " " & Effect & " at " & X & "," & Y) & ")"
    ' (how often State 2 comes depends on the time: only the last one)
    If State = 2 Then mLast = s Else mOver = mOver & mLast & s: mLast = ""
    If State <> 1 And mAnswer >= 0 Then Effect = mAnswer
End Sub

Private Sub TellOver()
    If mOver & mLast <> "" Then Tell "Target OLEDragOver" & mOver & mLast
    mOver = "": mLast = ""
End Sub

Public Sub Dropped(ByVal D As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim s As String, v As Variant, i As Long
    TellOver
    s = "Target OLEDragDrop " & Effect & " " & Button & Shift & " at " & X & "," & Y & ":"
    If D.GetFormat(vbCFText) Then
        v = D.GetData(vbCFText)
        For i = 1 To Len(v)
            s = s & IIf(AscW(Mid$(v, i, 1)) > 126, "<" & AscW(Mid$(v, i, 1)) & ">", Mid$(v, i, 1))
        Next
    End If
    If D.GetFormat(vbCFFiles) Then
        For Each v In D.Files: s = s & " [" & v & "]": Next
    End If
    If D.GetFormat(vbCFDIB) Then s = s & " a picture"
    Tell s
    If mAnswer >= 0 Then Effect = mAnswer
End Sub

Public Sub Completed(ByVal Who As String, ByVal Effect As Long)
    If mFed <> "" Then Tell Who & " OLEGiveFeedback" & mFed
    mFed = ""
    Tell Who & " OLECompleteDrag " & Effect
End Sub

' ---- the third copy: does what steps.txt says

Private Sub Drive()
    Dim t As Double, n As Integer, s As String, v As Variant, p As Variant
#If Win32 Then
#Else
    mDpy = XOpenDisplay(0)
#End If
    t = Timer
    Do While Timer - t < 30
        Pause 0.03
        If Dir$("steps.txt") <> "" Then
            n = FreeFile
            Open "steps.txt" For Input As #n
            Line Input #n, s
            Close #n
            If s <> "end" Then
                For Each v In Split(s, ",")
                    p = Split(Trim$(v) & " 0 0", " ")
                    DoStep p(0), Val(p(1)), Val(p(2))
                    Pause 0.06
                Next
            End If
            Kill "steps.txt"
            If s = "end" Then Exit Do
            t = Timer
        End If
    Loop
End Sub

' m: the mouse to a place of the screen; d, u: the left button; r, t: the right one; k: Esc; c, x: Ctrl down and up; w: wait
Private Sub DoStep(ByVal What As String, ByVal A As Long, ByVal B As Long)
#If Win32 Then
    Select Case What
    Case "m": SetCursorPos A, B
    Case "d": mouse_event 2, 0, 0, 0, 0
    Case "u": mouse_event 4, 0, 0, 0, 0
    Case "r": mouse_event 8, 0, 0, 0, 0
    Case "t": mouse_event 16, 0, 0, 0, 0
    Case "k": keybd_event 27, 1, 0, 0: keybd_event 27, 1, 2, 0
    Case "c": keybd_event 17, 29, 0, 0
    Case "x": keybd_event 17, 29, 2, 0
    Case "w": Pause A / 10
    End Select
#Else
    Select Case What
    Case "m": XTestFakeMotionEvent mDpy, -1, A, B, 0
    Case "d": XTestFakeButtonEvent mDpy, 1, 1, 0
    Case "u": XTestFakeButtonEvent mDpy, 1, 0, 0
    Case "r": XTestFakeButtonEvent mDpy, 3, 1, 0
    Case "t": XTestFakeButtonEvent mDpy, 3, 0, 0
    Case "k": XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, 65307), 1, 0: XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, 65307), 0, 0
    Case "c": XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, 65507), 1, 0
    Case "x": XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, 65507), 0, 0
    Case "w": Pause A / 10
    End Select
    XFlush mDpy
#End If
End Sub

Private Sub Order(ByVal What As String)
    Dim n As Integer
    n = FreeFile
    Open "steps.tmp" For Output As #n
    Print #n, What
    Close #n
    Name "steps.tmp" As "steps.txt"
End Sub

' "X Y" in twips on window W: the step that goes there
Private Function At(ByVal W As Long, ByVal X As Long, ByVal Y As Long) As String
    At = "m " & mAtX(W) + X \ 15 & " " & mAtY(W) + Y \ 15
End Function

Private Sub WhereIs(ByVal W As Long, ByVal hWnd As LongPtr)
    Dim p(0 To 1) As Long
#If Win32 Then
    ClientToScreen hWnd, p(0)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTranslateCoordinates mDpy, hWnd, XDefaultRootWindow(mDpy), 0, 0, p(0), p(1), c
#End If
    mAtX(W) = p(0): mAtY(W) = p(1)
End Sub

Private Sub Play(ByVal Name As String, ByVal Steps As String)
    Dim t As Double, n As Integer, s As String
    Tell "-- " & Name
    Order Steps
    t = Timer
    Do While Dir$("steps.txt") <> "" And Timer - t < 15: Pause 0.03: Loop
    Pause 0.25
    TellOver
    If Dir$("drags-other.txt") <> "" Then
        n = FreeFile
        Open "drags-other.txt" For Input As #n
        Do While Not EOF(n)
            Line Input #n, s
            Tell "   other: " & s
        Loop
        Close #n
        Kill "drags-other.txt"
    End If
End Sub

' From one place to another; What is done just before the button goes up.
Private Sub Drag(ByVal Name As String, ByVal W1 As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal W2 As Long, ByVal X2 As Long, ByVal Y2 As Long, Optional ByVal What As String = "w 1")
    Play Name, At(W1, X1, Y1) & ",w 1,d,w 1," & At(W1, X1 + 90, Y1) & "," & At(W1, X1 + 180, Y1 + 15) & "," & At(W2, X2 - 30, Y2) & "," & At(W2, X2, Y2) & "," & What & ",u"
End Sub

' ----

Private Sub Fill(ByVal F As Object)
    Dim i As Long
    For i = 1 To 5: F.List1.AddItem "Item " & i: Next
    Set F.Pic1.Picture = LoadPicture("picture.ico")
    F.Pic1.AutoRedraw = True
    F.Pic1.Line (0, 0)-(900, 900), vbRed, BF
    Set F.Pic1.Picture = F.Pic1.Image
End Sub

Private Function IsFront() As Boolean
    Dim i As Long
    For i = 1 To 4
#If Win32 Then
        If GetForegroundWindow() = GDrags.hWnd Then IsFront = True: Exit Function
#Else
        If GDrags.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Drags of GTK"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

Private Sub Clear(ByVal Name As String)
    If Dir$(Name) <> "" Then Kill Name
End Sub

Private Function Me1() As String
#If Win32 Then
    Me1 = App.Path & "\" & App.EXEName & ".exe "
#Else
    Me1 = App.Path & "/" & App.EXEName & " "
#End If
End Function

Sub Main()
    mAnswer = -1
    Select Case Command$
    Case "drive": Drive: Exit Sub
    Case "own": BeOther FDrags: Exit Sub
    Case "gtk": BeOther GDrags: Exit Sub
    Case "show": Fill GDrags: Fill FDrags: FDrags.Show: GDrags.Show: Exit Sub
    End Select
    Clear "steps.txt": Clear "drags-other.txt": Clear "ready.txt": Clear "stop.txt": Clear "kind.txt"
    Shell Me1() & "drive", vbNormalNoFocus
    Fill GDrags: Fill FDrags
    FDrags.Show
    GDrags.Show
    Pause 1
    WhereIs 0, GDrags.hWnd
    WhereIs 1, FDrags.hWnd
    If Command$ = "" Then
        mFile = FreeFile
        Open "drags.txt" For Output As #mFile
        If IsFront() Then Alone: Together: WithOther "own": WithOther "gtk" Else Tell "The form is not the active window"
    ElseIf Command$ = "mark" Then
        GDrags.Text1.SelStart = 4: GDrags.Text1.SelLength = 3: GDrags.Text1.SetFocus
        GDrags.Text2.Text = "a line" & vbCrLf & "another line"
        Drag "mark", 0, 700, 960, 0, 3250, 1100, "w 50"
    ElseIf Command$ = "frame" Then
        Drag "frame", 0, 500, 4000, 0, 3300, 4200, "w 50"
    End If
    Order "end"
    Unload GDrags
    Unload FDrags
    Tell "Forms " & Forms.Count
    If mFile <> 0 Then Close #mFile
End Sub

Private Sub PickTwo(ByVal T As Object)
    T.Text = "one two three"
    T.SelStart = 0: T.SelLength = 4
    T.SetFocus
    Pause 0.2
End Sub

Private Sub Alone()
    Drag "text with events", 0, 300, 300, 0, 3000, 300
    mAnswer = 1
    Drag "a copy, promised text", 0, 300, 300, 0, 3000, 300, StepOf(1)
    Drag "files", 0, 300, 300, 0, 3000, 300, StepOf(2)
    Drag "a picture", 0, 300, 300, 0, 3000, 300, StepOf(3)
    mAnswer = 0
    Drag "not wanted", 0, 300, 300, 0, 3000, 300, StepOf(0)
    mAnswer = -1
    Drag "Esc", 0, 300, 300, 0, 3000, 300, "k,w 2"
    Drag "to the form", 0, 300, 300, 0, 2600, 5250
    PushDrags = True
    Drag "a button that is dragged", 0, 2000, 3800, 0, 3000, 300
    PushDrags = False
    Play "and pressed", At(0, 2000, 3800) & ",d,u,w 1"
    With GDrags
    PickTwo .Text1
    Drag "text to the other box", 0, 420, 960, 0, 2900, 1000
    Tell .Text1.Text & "/" & .Text2.Text & "/" & .Text2.SelStart & " " & .Text2.SelLength
    PickTwo .Text1
    Drag "text with Ctrl", 0, 420, 960, 0, 4900, 1700, "c,w 1"
    Order "x": Pause 0.3
    Tell .Text1.Text & "/" & .Text2.Text
    .Text2.Text = "": .Text2.MaxLength = 2
    PickTwo .Text1
    Drag "MaxLength", 0, 420, 960, 0, 2900, 1000
    .Text2.MaxLength = 0
    PickTwo .Text1
    Drag "to its own end", 0, 420, 960, 0, 2450, 960
    Tell .Text1.SelStart & " " & .Text1.SelLength
    PickTwo .Text1
    Drag "on itself", 0, 420, 960, 0, 500, 960
    PickTwo .Text1
    Play "a click on the selection", At(0, 420, 960) & ",d,u,w 1"
    Tell (.Text1.SelStart < 4) & " " & .Text1.SelLength
    .Text2.Text = "a line" & vbCrLf & "another line"
    .Text2.SelStart = 0: .Text2.SelLength = 6
    .Text2.SetFocus
    Pause 0.2
    .Text1.Text = ""
    Drag "from the lines", 0, 2850, 900, 0, 300, 960
    Tell Replace(.Text2.Text, vbCrLf, "|")
    Drag "an item", 0, 500, 2200, 0, 2900, 1400
    .Combo1.SelStart = 0: .Combo1.SelLength = 6
    .Combo1.SetFocus
    Pause 0.2
    Drag "from the ComboBox", 0, 2850, 2310, 0, 2300, 960
    Tell .Combo1.Text
    Drag "picture to picture", 0, 500, 4000, 0, 3300, 4200
    .Text1.Enabled = False
    PickTwo .Text2
    Drag "disabled: on the form", 0, 2850, 900, 0, 300, 960
    .Text1.Enabled = True
    .Combo1.Text = "combo text"
    End With
End Sub

' What Source gives next, also in the other program: nothing to do for the mouse
Private Function StepOf(ByVal Kind As Long) As String
    Dim n As Integer
    n = FreeFile
    Open "kind.txt" For Output As #n
    Print #n, Kind
    Close #n
    StepOf = "w 1"
End Function

Private Function Kind() As Long
    Dim n As Integer
    If Dir$("kind.txt") = "" Then Exit Function
    n = FreeFile
    Open "kind.txt" For Input As #n
    Input #n, Kind
    Close #n
End Function

Private Sub Reset1(ByVal F As Object)
    F.Text2.Text = ""
    Set F.Pic2.Picture = Nothing
End Sub

Private Sub Both(ByVal Name As String, ByVal A As Long, ByVal B As Long)
    Drag Name & ": text with events", A, 300, 300, B, 3000, 300, StepOf(0)
    Drag Name & ": files", A, 300, 300, B, 3000, 300, StepOf(2)
    Drag Name & ": promised text", A, 300, 300, B, 3000, 300, StepOf(1)
    Drag Name & ": an item", A, 500, 2200, B, 2900, 1000
    Drag Name & ": a picture", A, 500, 4000, B, 3300, 4200, "c,w 1"
    Order "x": Pause 0.3
End Sub

Private Sub Together()
    Tell "---- a form of the other set in this program"
    Fill1
    Both "to it", 0, 1
    PickTwo GDrags.Text1
    Drag "text to it", 0, 420, 960, 1, 4900, 1700
    Tell GDrags.Text1.Text
    Fill1
    Both "from it", 1, 0
    PickTwo FDrags.Text1
    Drag "text from it", 1, 420, 960, 0, 4900, 1700
    Tell FDrags.Text1.Text
End Sub

Private Sub Fill1()
    Set GDrags.Pic1.Picture = GDrags.Pic1.Image
    Reset1 GDrags: Reset1 FDrags
End Sub

' ---- with another program

Private Sub BeOther(ByVal F As Object)
    Dim n As Integer
    mOther = True
    Fill F
    F.Left = 7200
    F.Show
    Pause 0.6
    WhereIs 0, F.hWnd
    n = FreeFile
    Open "ready.tmp" For Output As #n
    Print #n, mAtX(0); " "; mAtY(0)
    Close #n
    Name "ready.tmp" As "ready.txt"
    Do While Dir$("stop.txt") = "": Pause 0.05: Loop
    Unload F
    Kill "ready.txt"
    Kill "stop.txt"
End Sub

Private Sub WithOther(ByVal Which As String)
    Dim t As Double, n As Integer
    Tell "---- another program: " & Which
    Unload FDrags
    Shell Me1() & Which, vbNormalFocus
    t = Timer
    Do While Dir$("ready.txt") = "" And Timer - t < 15: Pause 0.1: Loop
    If Dir$("ready.txt") = "" Then Tell "It does not start": Exit Sub
    Pause 0.4
    n = FreeFile
    Open "ready.txt" For Input As #n
    Input #n, mAtX(1), mAtY(1)
    Close #n
    Fill1
    Unload FDrags
    Clear "drags-other.txt"
    Both "to it", 0, 1
    PickTwo GDrags.Text1
    Drag "text to it", 0, 420, 960, 1, 4900, 1700
    Tell GDrags.Text1.Text
    Both "from it", 1, 0
    n = FreeFile
    Open "stop.txt" For Output As #n
    Close #n
    t = Timer
    Do While Dir$("stop.txt") <> "" And Timer - t < 10: Pause 0.1: Loop
End Sub
