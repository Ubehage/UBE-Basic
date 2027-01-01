Attribute VB_Name = "Drive"
' Works the mouse and the keyboard as a person would, from a script: a test tool that knows nothing about the IDE.
'   click X Y [2] [right]    drag X1 Y1 X2 Y2    move X Y    wheel X Y Notches    wait Milliseconds
'   type Text                key C-S-F8 or HOME, ENTER, A-f ... several in one line
'   slide X1 Y1 X2 Y2 N      moves the mouse there in N steps
'   press / release          the left button, where the mouse is
'   pointer Name What        prints which mouse pointer is shown (arrow, ibeam, we, ns, wait, cross, all ...), and WRONG when it is not Name; What: a note
'   pointerfile File         (Linux) where a library made for this test writes what SetCursor said (README.md)
'   not Text                 (Windows) from here on the script ends before a key if the window in front has this in its title
'   only Text                from here on the script ends before a key unless the window in front has this in its title (or one of several, with | between)
'   until Text               waits until the title of the window in front has this in it
'   look X Y W H             remembers that part of the screen, and
'   changes                  waits until it looks different from then
'   rests Milliseconds       waits until it has looked different and then has stood still for so long (a status line that counts the seconds, for example)
'   A wait that lasts longer than LONGEST seconds ends the script and says STOPPED.
Option Explicit

#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Display As LongPtr) As Long
Private Declare Function XSync Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XkbKeycodeToKeysym Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Code As Long, ByVal Group As Long, ByVal Level As Long) As LongPtr
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Display As LongPtr, ByVal Code As Long, ByVal Down As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Display As LongPtr, ByVal Button As Long, ByVal Down As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Display As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal Micro As Long) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Display As LongPtr) As LongPtr
Private Declare Function XGetImage Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Drawable As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, ByVal Planes As LongPtr, ByVal Format As Long) As LongPtr
Private Declare Function XDestroyImage Lib "libX11.so.6" (ByVal Image As LongPtr) As Long
Private Declare Function XInternAtom Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Name As LongPtr, ByVal OnlyIfExists As Long) As LongPtr
Private Declare Function XGetWindowProperty Lib "libX11.so.6" (ByVal Display As LongPtr, ByVal Window As LongPtr, ByVal Name As LongPtr, ByVal Offset As LongPtr, ByVal Length As LongPtr, ByVal Delete As Long, ByVal Kind As LongPtr, KindIs As LongPtr, FormatIs As Long, Count As LongPtr, Left As LongPtr, Data As LongPtr) As Long
Private Declare Function XFree Lib "libX11.so.6" (ByVal Data As LongPtr) As Long
Private Declare Function memcpy Lib "libc.so.6" (ByVal Target As LongPtr, ByVal Source As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private mDisplay As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal DX As Long, ByVal DY As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As LongPtr)
Private Declare Function VkKeyScanW Lib "user32" (ByVal Letter As Integer) As Integer
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Declare Function GetCursorInfo Lib "user32" (ByVal Info As LongPtr) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal Instance As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal Text As LongPtr, ByVal Room As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As LongPtr, ByVal Width As Long, ByVal Height As Long) As LongPtr
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal Thing As LongPtr) As LongPtr
Private Declare Function BitBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, ByVal From As LongPtr, ByVal FromX As Long, ByVal FromY As Long, ByVal How As Long) As Long
Private Declare Function GetBitmapBits Lib "gdi32" (ByVal Bitmap As LongPtr, ByVal Bytes As Long, ByVal Bits As LongPtr) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal Thing As LongPtr) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
#End If
Private mNot As String, mOnly As String
Private mFile As String
Private mWrong As Long, mGood As Long
Private mPart(0 To 3) As Long, mSeen As String

Private Const LONGEST As Long = 300

Private Const K_SHIFT As Long = 1
Private Const K_CTRL As Long = 2
Private Const K_ALT As Long = 3
Private Const K_ALTGR As Long = 4

Public Sub Main()
    Dim f As Integer, s As String, w() As String, k As Long
    Console.Show
#If Linux Then
    mDisplay = XOpenDisplay(0)
    If mDisplay = 0 Then Console.WriteLine "no display": Exit Sub
#End If
    f = FreeFile
    Open Command$ For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        If Trim$(s) <> "" And Left$(s, 1) <> "#" Then
            w = Split(s & "     ", " ")
            If w(0) = "type" Or w(0) = "key" Then If InFront() Then Console.WriteLine "STOPPED: " & FrontTitle() & " is in front": Exit Sub
            Select Case w(0)
            Case "not": mNot = Trim$(Mid$(s, 5))
            Case "only": mOnly = Trim$(Mid$(s, 6))
            Case "click"
                At Val(w(1)), Val(w(2))
                For k = 1 To IIf(w(3) = "2", 2, 1)
                    Press IIf(InStr(s, "right") > 0, 3, 1), True: Rest 30
                    Press IIf(InStr(s, "right") > 0, 3, 1), False: Rest 40
                Next
            Case "move": At Val(w(1)), Val(w(2))
            Case "slide"
                For k = 0 To Val(w(5))
                    At Val(w(1)) + (Val(w(3)) - Val(w(1))) * k / Val(w(5)), Val(w(2)) + (Val(w(4)) - Val(w(2))) * k / Val(w(5))
                Next
            Case "press": Press 1, True
            Case "release": Press 1, False
            Case "pointerfile": mFile = Trim$(Mid$(s, 13))
            Case "pointer"
                Rest 60
                If ShownNow() = w(1) Then mGood = mGood + 1 Else mWrong = mWrong + 1
                Console.WriteLine IIf(ShownNow() = w(1), "good   ", "WRONG  ") & ShownNow() & " " & Mid$(s, 9)
            Case "drag"
                At Val(w(1)), Val(w(2)): Press 1, True: Rest 60
                For k = 1 To 8
                    At Val(w(1)) + (Val(w(3)) - Val(w(1))) * k / 8, Val(w(2)) + (Val(w(4)) - Val(w(2))) * k / 8: Rest 20
                Next
                Press 1, False
            Case "wheel": At Val(w(1)), Val(w(2)): Turn Val(w(3))
            Case "wait": Rest Val(w(1))
            Case "look"
                For k = 0 To 3
                    mPart(k) = Val(w(k + 1))
                Next
                mSeen = Picture()
            Case "until", "changes", "rests"
                If Not Waited(w(0), Trim$(Mid$(s, Len(w(0)) + 1))) Then Console.WriteLine "STOPPED: waited in vain: " & s: Exit Sub
            Case "type"
                For k = 6 To Len(s)
                    Letter AscW(Mid$(s, k, 1)): Rest 12
                Next
            Case "key"
                For k = 1 To UBound(w)
                    If w(k) <> "" Then KeyOf w(k): Rest 60
                Next
            Case Else: Console.WriteLine "unknown: " & s
            End Select
            Rest 80
        End If
    Loop
    Close #f
    If mGood + mWrong > 0 Then Console.WriteLine mGood & " pointers right, " & mWrong & " wrong"
    Rest 100
#If Linux Then
    XCloseDisplay mDisplay
#End If
End Sub

' Waits for what the line of the script says; False: it did not come.
Private Function Waited(ByVal How As String, ByVal What As String) As Boolean
    Dim began As Date, last As String, now1 As String, still As Long, other As Boolean
    began = Now
    last = mSeen
    Do
        If How = "until" Then
            If InStr(1, FrontTitle(), What, vbTextCompare) > 0 Then Waited = True: Exit Function
        Else
            now1 = Picture()
            If now1 <> mSeen Then other = True
            If How = "changes" And other Then Waited = True: Exit Function
            If now1 = last Then still = still + 50 Else still = 0: last = now1
            If How = "rests" And other And still >= Val(What) Then Waited = True: Exit Function
        End If
        Rest 50
    Loop Until DateDiff("s", began, Now) > LONGEST
End Function

' The points of the part of the screen that "look" named.
Private Function Picture() As String
    Dim s As String, n As Long
#If Linux Then
    Dim h As LongPtr, at1 As LongPtr, wide As Long
    XSync mDisplay, 0
    h = XGetImage(mDisplay, XDefaultRootWindow(mDisplay), mPart(0), mPart(1), mPart(2), mPart(3), -1, 2)
    If h = 0 Then Console.WriteLine "no picture": Exit Function
    memcpy VarPtr(at1), h + 16, 8           ' (XImage: data, bytes_per_line)
    memcpy VarPtr(wide), h + 44, 4
    n = wide * mPart(3)
    s = Space$(n \ 2)
    memcpy StrPtr(s), at1, n
    XDestroyImage h
#Else
    Dim screen1 As LongPtr, dc As LongPtr, bits As LongPtr, old As LongPtr
    screen1 = GetDC(0)
    dc = CreateCompatibleDC(screen1)
    bits = CreateCompatibleBitmap(screen1, mPart(2), mPart(3))
    old = SelectObject(dc, bits)
    BitBlt dc, 0, 0, mPart(2), mPart(3), screen1, mPart(0), mPart(1), &HCC0020
    SelectObject dc, old
    n = mPart(2) * mPart(3) * 4
    s = Space$(n \ 2)
    GetBitmapBits bits, n, StrPtr(s)
    DeleteObject bits: DeleteDC dc: ReleaseDC 0, screen1
#End If
    Picture = s
End Function

Private Function FrontTitle() As String
    Dim t As String, n As Long
#If Linux Then
    Dim h As LongPtr
    t = Told(XDefaultRootWindow(mDisplay), "_NET_ACTIVE_WINDOW", n)
    If n = 0 Then Exit Function
    memcpy VarPtr(h), StrPtr(t), 8
    If h = 0 Then Exit Function
    t = Told(h, "_NET_WM_NAME", n)
    FrontTitle = StrConv(LeftB$(t, n), vbUnicode)          ' (UTF-8: enough for the letters of a script)
#Else
    t = Space$(300)
    n = GetWindowTextW(GetForegroundWindow(), StrPtr(t), 300)
    FrontTitle = Left$(t, n)
#End If
End Function

#If Linux Then
' What a window says of itself, as bytes; Count: how many of them.
Private Function Told(ByVal Window As LongPtr, ByVal Name As String, Count As Long) As String
    Dim b() As Byte, kind As LongPtr, form As Long, n As LongPtr, rest1 As LongPtr, p As LongPtr, s As String
    Count = 0
    b = StrConv(Name & vbNullChar, vbFromUnicode)
    If XGetWindowProperty(mDisplay, Window, XInternAtom(mDisplay, VarPtr(b(0)), 0), 0, 200, 0, 0, kind, form, n, rest1, p) <> 0 Then Exit Function
    If p = 0 Then Exit Function
    Count = n * IIf(form = 32, 8, form \ 8)
    s = Space$(Count \ 2 + 4)
    If Count > 0 Then memcpy StrPtr(s), p, Count
    XFree p
    Told = s
End Function
#End If

' The mouse pointer that is on the screen.
Private Function ShownNow() As String
    Dim h As LongPtr, k As Long
#If Linux Then
    Dim f As Integer, s As String
    f = FreeFile
    Open mFile For Input As #f
    If Not EOF(f) Then Line Input #f, s
    Close #f
    h = Val(s)
#Else
    Dim info(0 To 2) As LongPtr           ' CURSORINFO: size and flags, the handle, the place
    info(0) = 24
    If GetCursorInfo(VarPtr(info(0))) = 0 Then ShownNow = "none": Exit Function
    If info(0) = 24 Then ShownNow = "hidden": Exit Function
    h = info(1)
#End If
    For k = 0 To 8
#If Linux Then
        If h = Choose(k + 1, 32512, 32513, 32514, 32515, 32642, 32643, 32644, 32645, 32646) Then Exit For
#Else
        If h = LoadCursorW(0, Choose(k + 1, 32512, 32513, 32514, 32515, 32642, 32643, 32644, 32645, 32646)) Then Exit For
#End If
    Next
    If k > 8 Then ShownNow = "other" & h Else ShownNow = Choose(k + 1, "arrow", "ibeam", "wait", "cross", "nwse", "nesw", "we", "ns", "all")
End Function

Private Sub Rest(ByVal Milliseconds As Long)
#If Linux Then
    XSync mDisplay, 0
    usleep Milliseconds * 1000
#Else
    Sleep Milliseconds
#End If
End Sub

' Whether a window that must not get the keys is the one in front.
Private Function InFront() As Boolean
    Dim one As Variant, isIt As Boolean
    For Each one In Split(mOnly, "|")
        If InStr(1, FrontTitle(), one, vbTextCompare) > 0 Then isIt = True
    Next
    If mOnly <> "" And Not isIt Then InFront = True: Exit Function
#If Not Linux Then
    If mNot <> "" Then InFront = InStr(1, FrontTitle(), mNot, vbTextCompare) > 0
#End If
End Function

Private Sub At(ByVal X As Long, ByVal Y As Long)
#If Linux Then
    XTestFakeMotionEvent mDisplay, -1, X, Y, 0
#Else
    SetCursorPos X, Y
    mouse_event 1, 0, 0, 0, 0
#End If
    Rest 40
End Sub

Private Sub Press(ByVal Button As Long, ByVal Down As Boolean)
#If Linux Then
    XTestFakeButtonEvent mDisplay, Button, IIf(Down, 1, 0), 0
#Else
    If Button = 1 Then mouse_event IIf(Down, 2, 4), 0, 0, 0, 0 Else mouse_event IIf(Down, 8, 16), 0, 0, 0, 0
#End If
End Sub

Private Sub Turn(ByVal Notches As Long)
    Dim k As Long
    For k = 1 To Abs(Notches)
#If Linux Then
        XTestFakeButtonEvent mDisplay, IIf(Notches > 0, 4, 5), 1, 0
        XTestFakeButtonEvent mDisplay, IIf(Notches > 0, 4, 5), 0, 0
#Else
        mouse_event &H800, 0, 0, 120 * Sgn(Notches), 0
#End If
        Rest 30
    Next
End Sub

' Key: the system's own number of it.
Private Sub KeyNow(ByVal Key As Long, ByVal Down As Boolean)
#If Linux Then
    XTestFakeKeyEvent mDisplay, Key, IIf(Down, 1, 0), 0
#Else
    ' (the arrows and their neighbours are the extended ones)
    keybd_event Key And 255, 0, IIf(Down, 0, 2) Or IIf(Key >= 33 And Key <= 46, 1, 0), 0
#End If
End Sub

Private Sub Held(ByVal Which As Long, ByVal Down As Boolean)
#If Linux Then
    KeyNow XKeysymToKeycode(mDisplay, Choose(Which, &HFFE1&, &HFFE3&, &HFFE9&, &HFE03&)), Down
#Else
    If Which = K_ALTGR Then KeyNow 17, Down: KeyNow 18, Down Else KeyNow Choose(Which, 16, 17, 18), Down
#End If
End Sub

Private Sub Letter(ByVal Code As Long)
    Dim key As Long, level As Long
#If Linux Then
    Dim sym As Long
    sym = IIf(Code > 255 And Code <> 8364, &H1000000 + Code, Code)               ' (the euro has a number of its own: 20AC)
    key = XKeysymToKeycode(mDisplay, sym)
    For level = 0 To 3
        If XkbKeycodeToKeysym(mDisplay, key, 0, level) = sym Then Exit For
    Next
    If key = 0 Or level = 4 Then Console.WriteLine "no key for " & Code: Exit Sub
#Else
    key = VkKeyScanW(Code)
    If (key And &HFFFF&) = &HFFFF& Then Console.WriteLine "no key for " & Code: Exit Sub
    If (key And &H600) = &H600 Then level = 2
    If (key And &H100) <> 0 Then level = level + 1
    key = key And 255
#End If
    If (level And 1) <> 0 Then Held K_SHIFT, True
    If (level And 2) <> 0 Then Held K_ALTGR, True
    KeyNow key, True: Rest 5: KeyNow key, False
    If (level And 2) <> 0 Then Held K_ALTGR, False
    If (level And 1) <> 0 Then Held K_SHIFT, False
End Sub

Private Sub KeyOf(ByVal Name As String)
    Dim held1 As Boolean, held2 As Boolean, held3 As Boolean, key As Long, names As String, p As Long
    Do While Mid$(Name, 2, 1) = "-" And Len(Name) > 2
        Select Case Left$(Name, 1)
        Case "S": held1 = True
        Case "C": held2 = True
        Case "A": held3 = True
        End Select
        Name = Mid$(Name, 3)
    Loop
    names = " BACK TAB ENTER ESC PGUP PGDN END HOME LEFT UP RIGHT DOWN INS DEL SPACE BREAK "
    p = InStr(names, " " & Name & " ")
    If Name Like "F#" Or Name Like "F##" Then
#If Linux Then
        key = XKeysymToKeycode(mDisplay, &HFFBE& + Val(Mid$(Name, 2)) - 1)
#Else
        key = 111 + Val(Mid$(Name, 2))
#End If
    ElseIf p > 0 Then
        p = UBound(Split(Left$(names, p), " "))
#If Linux Then
        key = XKeysymToKeycode(mDisplay, Choose(p, &HFF08&, &HFF09&, &HFF0D&, &HFF1B&, &HFF55&, &HFF56&, &HFF57&, &HFF50&, &HFF51&, &HFF52&, &HFF53&, &HFF54&, &HFF63&, &HFFFF&, 32, &HFF13&))
#Else
        key = Choose(p, 8, 9, 13, 27, 33, 34, 35, 36, 37, 38, 39, 40, 45, 46, 32, 3)
#End If
    Else
#If Linux Then
        key = XKeysymToKeycode(mDisplay, Asc(Name))
#Else
        key = VkKeyScanW(AscW(Name)) And 255
#End If
    End If
    If held2 Then Held K_CTRL, True
    If held3 Then Held K_ALT, True
    If held1 Then Held K_SHIFT, True
    KeyNow key, True: Rest 20: KeyNow key, False
    If held1 Then Held K_SHIFT, False
    If held3 Then Held K_ALT, False
    If held2 Then Held K_CTRL, False
End Sub
