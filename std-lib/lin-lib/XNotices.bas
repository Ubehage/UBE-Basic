Attribute VB_Name = "XNotices"
' What the X server tells SysInfo objects: the clipboard, the screens, the keyboard's layout, the desktop's look, which program is in front, and
' whether the screen is dark; and keys that the program wants whoever has the focus (SysInfo.AddHotKey). A connection of its own (XWire) serves it, so
' a program without windows can have it too and nothing mixes with the events of the forms. Without an X server these events do not come.
Option Explicit

Private Declare Function getpid Lib "libc.so.6" () As Long

' The server's extensions
Private Enum Extensions
    ExtNone
    ExtFixes
    ExtRandr
    ExtXkb
    ExtDpms
End Enum

Private PerThread mWire As XWire                    ' the connection, Nothing for none
Private PerThread mRoot As Long
Private PerThread mMajor(0 To 4) As Long            ' an extension's own number
Private PerThread mBase(0 To 4) As Long             ' the number of the first event of an extension, 0: it is not there
Private PerThread mL() As Long                      ' a request
Private PerThread mClipClock As Long
Private PerThread mScreenClock As Long
Private PerThread mLayoutClock As Long
Private PerThread mLayoutName As Long               ' atoms
Private PerThread mLayout As String                 ' the keyboard's languages and the one in use
Private PerThread mLookClock As Long
Private PerThread mLookOwner As Long                ' the window of the program that has the desktop's settings
Private PerThread mLookSelection As Long
Private PerThread mLookName As Long
Private PerThread mLook As String
Private PerThread mFrontClock As Long
Private PerThread mFrontName As Long
Private PerThread mPidName As Long
Private PerThread mIsFront As Boolean
Private PerThread mDpmsClock As Long
Private PerThread mDark As Boolean
Private PerThread mClipName As Long
Private PerThread mGlassClock As Long
Private PerThread mGlassName As Long
Private PerThread mKeys() As Long                   ' the hot keys: Windows' code + 256 * Shift
Private PerThread mKeyCount As Long
Private PerThread mKeyMap() As Long                 ' Windows' code of each of the server's keys
Private PerThread mLastUp As Long                   ' the key that went up last, and when: one that is held goes up and down at the same time
Private PerThread mLastTime As Long
Private PerThread mDpmsTells As Boolean             ' the server tells of it (DPMS 1.2), else it is asked again and again

Public Sub NoticesStart()
    If [@Handled]("SysInfo", "ClipboardChanged") Then WatchClipboard
    If [@Handled]("SysInfo", "DisplayChanged") Then WatchScreens
    If [@Handled]("SysInfo", "KeyboardLayoutChanged") Then WatchLayout
    If [@Handled]("SysInfo", "ThemeChanged") Then WatchLook
    If [@Handled]("SysInfo", "ProgramActivated") Then
        WatchFront
    ElseIf [@Handled]("SysInfo", "ProgramDeactivated") Then
        WatchFront
    End If
    If [@Handled]("SysInfo", "MonitorPower") Then WatchDpms
    If [@Handled]("SysInfo", "CompositorChanged") Then WatchGlass
End Sub

' ---------------------------------------------------------------- the connection

Private Function Connected() As Boolean
    Dim w As XWire
    If mWire Is Nothing Then
        Set w = New XWire
        If Not w.Dial() Then Exit Function
        Set mWire = w
        mRoot = w.Root
        ReDim mL(0 To 31)
        mKeyCount = 0
        WatchEnds AddressOf DropServer, 0
        Watching w.Fd, AddressOf ServerTold         ' (which closes it at the end)
        Listen mRoot
    End If
    Connected = True
End Function

Private Function DropServer(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Set mWire = Nothing
End Function

' Sends the first Longs of mL as a request, Opcode of the extension or of X itself; the first Long is the head. Gives its number.
Private Function Send(ByVal Extension As Extensions, ByVal Opcode As Long, ByVal Longs As Long) As Long
    If Extension = ExtNone Then Send = mWire.Request(Opcode, 0, mL, Longs) Else Send = mWire.Request(mMajor(Extension), Opcode, mL, Longs)
End Function

' The same, and waits for the answer: its address (MemFree it), 0 for an error.
Private Function Ask(ByVal Extension As Extensions, ByVal Opcode As Long, ByVal Longs As Long) As LongLong
    Send Extension, Opcode, Longs
    Ask = mWire.Answer()
End Function

' Puts a text into mL from the Long At on; gives how many Longs the request has then.
Private Function PutName(ByVal Name As String, ByVal At As Long) As Long
    Dim i As Long
    PutName = At + (Len(Name) + 3) \ 4
    mL(PutName - 1) = 0
    For i = 1 To Len(Name)
        MemByte(VarPtr(mL(At)) + i - 1) = Asc(Mid$(Name, i, 1))
    Next
End Function

Private Function HasExtension(ByVal Which As Extensions, ByVal Name As String) As Boolean
    Dim r As LongLong
    mL(1) = Len(Name)
    r = Ask(ExtNone, 98, PutName(Name, 2))          ' QueryExtension
    If r = 0 Then Exit Function
    HasExtension = (MemByte(r + 8) <> 0)
    mMajor(Which) = MemByte(r + 9)
    mBase(Which) = MemByte(r + 10)
    MemFree r
End Function

Private Function AtomOf(ByVal Name As String) As Long
    Dim r As LongLong
    mL(1) = Len(Name)
    r = Ask(ExtNone, 16, PutName(Name, 2))
    If r <> 0 Then AtomOf = MemLong(r + 8): MemFree r
End Function

' The window's changes are told: those of its properties, and its end.
Private Sub Listen(ByVal Window As Long)
    mL(1) = Window: mL(2) = &H800: mL(3) = &H420000      ' event mask: StructureNotify, PropertyChange
    Send ExtNone, 2, 4
End Sub

' A property's answer (MemFree it), its value from 32 on; Bytes: how many. 0 when there is none.
Private Function ValueOf(ByVal Window As Long, ByVal Name As Long, ByRef Bytes As Long) As LongLong
    Bytes = 0
    mL(1) = Window: mL(2) = Name: mL(3) = 0: mL(4) = 0: mL(5) = 16384
    ValueOf = Ask(ExtNone, 20, 6)
    If ValueOf <> 0 Then Bytes = MemLong(ValueOf + 16) * (MemByte(ValueOf + 1) \ 8)
End Function

' A property that is one number, 0 when there is none.
Private Function NumberOf(ByVal Window As Long, ByVal Name As Long) As Long
    Dim p As LongLong, n As Long
    If Window = 0 Then Exit Function
    p = ValueOf(Window, Name, n)
    If n >= 4 Then NumberOf = MemLong(p + 32)
    If p <> 0 Then MemFree p
End Function

' ---------------------------------------------------------------- what comes

Private Function ServerTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    TakeEvents
End Function

' Every event starts a clock at most: while an answer is waited for more events may come, and what they mean is looked up when all is quiet.
' So this also runs after each question to the server.
Private Sub TakeEvents()
    Dim e As LongLong, k As Long
    If mWire Is Nothing Then Exit Sub
    Do
        e = mWire.NextEvent()
        If e = 0 Then Exit Do
        k = MemByte(e) And 127
        Select Case k
        Case 2, 3: If [@Handled]("SysInfo", "HotKey") Then HotKeyCame e, k = 2       ' KeyPress, KeyRelease
        Case 17                                     ' DestroyNotify
            If MemLong(e + 8) = mLookOwner And mLookOwner <> 0 Then mLookOwner = 0: RingIn mLookClock, 100
        Case 22                                     ' ConfigureNotify
            If MemLong(e + 8) = mRoot And mScreenClock > 0 Then RingIn mScreenClock, 100
        Case 28                                     ' PropertyNotify
            Select Case MemLong(e + 8)
            Case 0
            Case mLayoutName: RingIn mLayoutClock, 50
            Case mFrontName: RingIn mFrontClock, 100
            Case mLookName: RingIn mLookClock, 100
            End Select
        Case 33                                     ' ClientMessage: another program has the desktop's settings now
            If MemLong(e + 16) = mLookSelection And mLookSelection <> 0 Then RingIn mLookClock, 100
        Case 35                                     ' GenericEvent
            If mDpmsTells Then RingIn mDpmsClock, 10
        Case Else
            If k = mBase(ExtFixes) Then
                If MemLong(e + 12) = mClipName Then RingIn mClipClock, 10 Else RingIn mGlassClock, 200
            ElseIf k = mBase(ExtRandr) Or k = mBase(ExtRandr) + 1 Then
                RingIn mScreenClock, 100
            ElseIf k = mBase(ExtXkb) Then
                RingIn mLayoutClock, 50
            End If
        End Select
        If mWire Is Nothing Then Exit Sub           ' (a HotKey ended the watching)
    Loop
    If Not mWire.IsOver Then Exit Sub
    Unwatch mWire.Fd                                ' the server has gone
    Set mWire = Nothing
End Sub

' ---------------------------------------------------------------- the clipboard

Private Function HasFixes() As Boolean
    Dim r As LongLong
    If Not Connected() Then Exit Function
    If Not HasExtension(ExtFixes, "XFIXES") Then Exit Function
    mL(1) = 5: mL(2) = 0                            ' (it wants to know our version first)
    r = Ask(ExtFixes, 0, 3)
    If r = 0 Then Exit Function
    MemFree r
    HasFixes = True
End Function

Private Sub WatchClipboard()
    If Not HasFixes() Then Exit Sub
    mClipName = AtomOf("CLIPBOARD")
    mClipClock = NewClock(AddressOf ClipRest)
    mL(1) = mRoot: mL(2) = mClipName: mL(3) = 1       ' SelectSelectionInput: another owner
    Send ExtFixes, 2, 4
    TakeEvents
End Sub

Private Function ClipRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mClipClock
    Announce TellClipboard
End Function

' ---------------------------------------------------------------- the screens

Private Sub WatchScreens()
    Dim r As LongLong
    If Not Connected() Then Exit Sub
    mScreenClock = NewClock(AddressOf ScreensRest)
    If HasExtension(ExtRandr, "RANDR") Then
        mL(1) = 1: mL(2) = 3
        r = Ask(ExtRandr, 0, 3)
        If r <> 0 Then MemFree r
        mL(1) = mRoot: mL(2) = 7         ' RRSelectInput: the screen, its parts, its monitors
        Send ExtRandr, 4, 3
    End If
    TakeEvents
End Sub

Private Function ScreensRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mScreenClock
    If Dpy <> 0 Then XLib.XSync Dpy, 0: ReadScreens False       ' (what Screen and the forms know)
    Announce TellDisplay
End Function

' ---------------------------------------------------------------- the keyboard

Private Sub WatchLayout()
    Dim r As LongLong
    If Not Connected() Then Exit Sub
    If Not HasExtension(ExtXkb, "XKEYBOARD") Then Exit Sub
    mL(1) = 1                            ' UseExtension 1.0
    r = Ask(ExtXkb, 0, 2)
    If r = 0 Then Exit Sub
    MemFree r
    mLayoutName = AtomOf("_XKB_RULES_NAMES")
    mLayoutClock = NewClock(AddressOf LayoutRest)
    mL(1) = &H40100: mL(2) = 0: mL(3) = 0: mL(4) = &H100010       ' SelectEvents: StateNotify when the group changes
    Send ExtXkb, 1, 5
    mLayout = LayoutNow()
    TakeEvents
End Sub

' The names of the layouts and the number of the one in use.
Private Function LayoutNow() As String
    Dim p As LongLong, n As Long, i As Long
    p = ValueOf(mRoot, mLayoutName, n)
    For i = 32 To 31 + n
        LayoutNow = LayoutNow & ChrW$(MemByte(p + i))
    Next
    If p <> 0 Then MemFree p
    mL(1) = &H100
    p = Ask(ExtXkb, 4, 2)                           ' GetState
    If p <> 0 Then LayoutNow = LayoutNow & MemByte(p + 12): MemFree p
End Function

Private Function LayoutRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim s As String
    FdRead mLayoutClock
    If mWire Is Nothing Then Exit Function
    s = LayoutNow()
    TakeEvents
    If s = mLayout Then Exit Function
    mLayout = s
    Announce TellKeyboardLayout
End Function

' ---------------------------------------------------------------- the desktop's look (XSETTINGS)

Private Sub WatchLook()
    If Not Connected() Then Exit Sub
    mLookSelection = AtomOf("_XSETTINGS_S" & mWire.Screen)
    mLookName = AtomOf("_XSETTINGS_SETTINGS")
    mLookClock = NewClock(AddressOf LookRest)
    mLook = LookNow()
    TakeEvents
End Sub

' The names and values of the settings that change how things look.
Private Function LookNow() As String
    Dim r As LongLong, owner As Long, p As LongLong, n As Long, at As Long, i As Long, k As Long, size As Long, name As String, value As String
    mL(1) = mLookSelection
    r = Ask(ExtNone, 23, 2)                         ' GetSelectionOwner
    If r <> 0 Then owner = MemLong(r + 8): MemFree r
    If owner = 0 Then Exit Function
    If owner <> mLookOwner Then Listen owner: mLookOwner = owner
    p = ValueOf(owner, mLookName, n)
    If n > 12 Then
        ' the order of bytes (0: the low one first), at 8 how many; each: its type, the name's length at 2, name, serial, value
        If MemByte(p + 32) = 0 Then k = MemLong(p + 40)
        at = 12
        For i = 1 To k
            If at + 8 > n Then Exit For
            size = MemInteger(p + 34 + at) And 65535
            If at + size + 12 > n Then Exit For
            name = Latin(p + 36 + at, size)
            at = at + 8 + (size + 3 And Not 3)
            Select Case MemByte(p + 32 + at - 8 - (size + 3 And Not 3))
            Case 0                                  ' a number
                value = MemLong(p + 32 + at): at = at + 4
            Case 1                                  ' a text
                size = MemLong(p + 32 + at)
                If size < 0 Or at + size > n Then Exit For
                value = Latin(p + 36 + at, size)
                at = at + 4 + (size + 3 And Not 3)
            Case 2                                  ' a color
                value = MemLongLong(p + 32 + at): at = at + 8
            Case Else: Exit For
            End Select
            Select Case name
            Case "Net/ThemeName", "Net/IconThemeName", "Gtk/FontName", "Gtk/ColorScheme", "Gtk/CursorThemeName", "Gtk/ApplicationPreferDarkTheme", _
                "Xft/DPI", "Xft/Antialias", "Xft/Hinting", "Xft/HintStyle", "Xft/RGBA"
                LookNow = LookNow & name & "=" & value & vbLf
            End Select
        Next
    End If
    If p <> 0 Then MemFree p
End Function

Private Function Latin(ByVal Address As LongLong, ByVal Bytes As Long) As String
    Dim i As Long
    Latin = Space$(Bytes)
    For i = 0 To Bytes - 1
        MemInteger(StrPtr(Latin) + i * 2) = MemByte(Address + i)
    Next
End Function

Private Function LookRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim s As String
    FdRead mLookClock
    If mWire Is Nothing Then Exit Function
    s = LookNow()
    TakeEvents
    If s = "" Or s = mLook Then Exit Function       ' (nobody has them for a moment)
    mLook = s
    ThemeSoon
End Function

' ---------------------------------------------------------------- the program in front

' The window manager tells which window the user works in; its program's number stands on it.
Private Sub WatchFront()
    If Not Connected() Then Exit Sub
    mPidName = AtomOf("_NET_WM_PID")
    mFrontName = AtomOf("_NET_ACTIVE_WINDOW")
    mFrontClock = NewClock(AddressOf FrontRest)
    mIsFront = (NumberOf(NumberOf(mRoot, mFrontName), mPidName) = getpid())
    TakeEvents
End Sub

Private Function FrontRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim now As Boolean
    FdRead mFrontClock
    If mWire Is Nothing Then Exit Function
    now = (NumberOf(NumberOf(mRoot, mFrontName), mPidName) = getpid())
    TakeEvents
    If now = mIsFront Then Exit Function
    mIsFront = now
    Announce IIf(now, TellActivated, TellDeactivated)
End Function

' ---------------------------------------------------------------- the screen goes dark

Private Sub WatchDpms()
    Dim r As LongLong
    If Not Connected() Then Exit Sub
    If Not HasExtension(ExtDpms, "DPMS") Then Exit Sub
    mL(1) = &H20001                      ' GetVersion: we know 1.2
    r = Ask(ExtDpms, 0, 2)
    If r = 0 Then Exit Sub
    mDpmsTells = (MemInteger(r + 8) = 1 And MemInteger(r + 10) >= 2)
    MemFree r
    r = Ask(ExtDpms, 1, 1)                          ' Capable
    If r = 0 Then Exit Sub
    If MemByte(r + 8) = 0 Then MemFree r: Exit Sub
    MemFree r
    mDpmsClock = NewClock(AddressOf DpmsRest)
    If mDpmsTells Then
        mL(1) = 1                        ' SelectInput
        Send ExtDpms, 8, 2
    Else
        RingIn mDpmsClock, 2000
    End If
    mDark = DarkNow()
    TakeEvents
End Sub

Private Function DarkNow() As Boolean
    Dim r As LongLong
    r = Ask(ExtDpms, 7, 1)                          ' Info
    If r = 0 Then Exit Function
    DarkNow = (MemInteger(r + 8) <> 0 And MemByte(r + 10) <> 0)
    MemFree r
End Function

Private Function DpmsRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim now As Boolean
    FdRead mDpmsClock
    If mWire Is Nothing Then Exit Function
    now = DarkNow()
    TakeEvents
    If Not mDpmsTells Then RingIn mDpmsClock, 2000
    If now = mDark Then Exit Function
    mDark = now
    Announce TellMonitorPower, -CLng(Not now)
End Function

' ---------------------------------------------------------------- glass and shadows

' The program that puts the windows together has a selection as long as it works.
Private Sub WatchGlass()
    If Not HasFixes() Then Exit Sub
    mGlassName = AtomOf("_NET_WM_CM_S" & mWire.Screen)
    mGlassClock = NewClock(AddressOf GlassRest)
    mL(1) = mRoot: mL(2) = mGlassName: mL(3) = 7    ' another owner, its window or itself is gone
    Send ExtFixes, 2, 4
    TakeEvents
End Sub

Private Function GlassRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mGlassClock
    Announce TellCompositor
End Function

' ---------------------------------------------------------------- hot keys

' The server gives the key to this program whoever has the focus. False: another program has it, or there is no such key.
Public Function HotKeyAdd(ByVal Key As Long) As Boolean
    Dim i As Long
    If Not Connected() Then Exit Function
    For i = 0 To mKeyCount - 1
        If mKeys(i) = Key Then HotKeyAdd = True: Exit Function
    Next
    If Not Grab(Key, True) Then Grab Key, False: Exit Function
    ReDim Preserve mKeys(0 To mKeyCount)
    mKeys(mKeyCount) = Key
    mKeyCount = mKeyCount + 1
    HotKeyAdd = True
    TakeEvents
End Function

Public Sub HotKeyDrop(ByVal Key As Long)
    Dim i As Long
    If mWire Is Nothing Then Exit Sub
    For i = 0 To mKeyCount - 1
        If mKeys(i) = Key Then
            Grab Key, False
            mKeyCount = mKeyCount - 1
            mKeys(i) = mKeys(mKeyCount)
            TakeEvents
            Exit Sub
        End If
    Next
End Sub

' The key with each of the locks, which X counts as part of what is held. Takes: else it is given back.
Private Function Grab(ByVal Key As Long, ByVal Takes As Boolean) As Boolean
    Dim code As Long, i As Long, held As Long, number As Long, bad As Boolean
    code = CodeFor(Key And 255)
    If code = 0 Then Exit Function
    held = HeldOf(Key \ 256)
    For i = 0 To 3
        mL(1) = mRoot
        If Takes Then
            mL(2) = (held Or Choose(i + 1, 0, 2, 16, 18)) + code * 65536 + &H1000000     ' the mouse goes on,
            mL(3) = 1                               ' and the keyboard
            number = Send(ExtNone, 33, 4)           ' GrabKey
            If mWire.HasFailed(number) Then bad = True
        Else
            mL(2) = held Or Choose(i + 1, 0, 2, 16, 18)
            mWire.Request 34, code, mL, 3           ' UngrabKey
        End If
    Next
    Grab = Not bad
End Function

' Shift, Ctrl, Alt, Windows key: Shift, Control, Mod1, Mod4 of X.
Private Function HeldOf(ByVal Shift As Long) As Long
    HeldOf = (Shift And 1) + (Shift And 2) * 2 + (Shift And 4) * 2 + (Shift And 8) * 8
End Function

' The server's key for Windows' code, 0 for none.
Private Function CodeFor(ByVal Vk As Long) As Long
    Dim r As LongLong, c As Long, wide As Long
    mL(1) = 8 + 248 * 256
    r = Ask(ExtNone, 101, 2)                        ' GetKeyboardMapping
    If r = 0 Then Exit Function
    ReDim mKeyMap(0 To 255)
    wide = MemByte(r + 1)
    For c = 8 To 255
        mKeyMap(c) = XEvents.KeyOfSym(MemLong(r + 32 + (c - 8) * wide * 4), c, False)
        If mKeyMap(c) = Vk And CodeFor = 0 Then CodeFor = c
    Next
    MemFree r
End Function

Private Sub HotKeyCame(ByVal E As LongLong, ByVal IsDown As Boolean)
    Dim code As Long, held As Long, i As Long, when As Long
    code = MemByte(E + 1): when = MemLong(E + 4)
    If Not IsDown Then mLastUp = code: mLastTime = when: Exit Sub
    If code = mLastUp And when = mLastTime Then Exit Sub
    held = MemInteger(E + 28) And (1 Or 4 Or 8 Or 64)
    For i = 0 To mKeyCount - 1
        If (mKeys(i) And 255) = mKeyMap(code) And HeldOf(mKeys(i) \ 256) = held Then
            Announce TellHotKey, mKeys(i) And 255, mKeys(i) \ 256
            Exit Sub
        End If
    Next
End Sub
