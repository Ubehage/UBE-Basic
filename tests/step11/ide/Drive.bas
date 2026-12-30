Attribute VB_Name = "Drive"
' Works the mouse and the keyboard as a person would, from a script: a test tool that knows nothing about the IDE.
'   click X Y [2] [right]    drag X1 Y1 X2 Y2    move X Y    wheel X Y Notches    wait Milliseconds
'   type Text                key C-S-F8 or HOME, ENTER, A-f ... several in one line
'   not Text                 (Windows) from here on the script ends before a key if the window in front has this in its title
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
Private mDisplay As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal DX As Long, ByVal DY As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As LongPtr)
Private Declare Function VkKeyScanW Lib "user32" (ByVal Letter As Integer) As Integer
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal Text As LongPtr, ByVal Room As Long) As Long
#End If
Private mNot As String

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
            If w(0) = "type" Or w(0) = "key" Then If InFront() Then Console.WriteLine "STOPPED: " & mNot & " is in front": Exit Sub
            Select Case w(0)
            Case "not": mNot = Trim$(Mid$(s, 5))
            Case "click"
                At Val(w(1)), Val(w(2))
                For k = 1 To IIf(w(3) = "2", 2, 1)
                    Press IIf(InStr(s, "right") > 0, 3, 1), True: Rest 30
                    Press IIf(InStr(s, "right") > 0, 3, 1), False: Rest 40
                Next
            Case "move": At Val(w(1)), Val(w(2))
            Case "drag"
                At Val(w(1)), Val(w(2)): Press 1, True: Rest 60
                For k = 1 To 8
                    At Val(w(1)) + (Val(w(3)) - Val(w(1))) * k / 8, Val(w(2)) + (Val(w(4)) - Val(w(2))) * k / 8: Rest 20
                Next
                Press 1, False
            Case "wheel": At Val(w(1)), Val(w(2)): Turn Val(w(3))
            Case "wait": Rest Val(w(1))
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
    Rest 100
#If Linux Then
    XCloseDisplay mDisplay
#End If
End Sub

Private Sub Rest(ByVal Milliseconds As Long)
#If Linux Then
    XSync mDisplay, 0
    usleep Milliseconds * 1000
#Else
    Sleep Milliseconds
#End If
End Sub

' Whether the window that must not get the keys is the one in front.
Private Function InFront() As Boolean
#If Not Linux Then
    Dim t As String, n As Long
    If mNot = "" Then Exit Function
    t = Space$(300)
    n = GetWindowTextW(GetForegroundWindow(), StrPtr(t), 300)
    InFront = InStr(1, Left$(t, n), mNot, vbTextCompare) > 0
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
