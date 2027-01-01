Attribute VB_Name = "SysKeys"
' The keyboard for SendKeys on Linux: keys go to the X server as if they were typed (XTest). Only std-lib sees these names; win-lib has a
' module with the same procedures.
Option Explicit

Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XGetKeyboardMapping Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal First As Byte, ByVal Count As Long, _
    ByRef PerKey As Long) As LongPtr
Private Declare Function XChangeKeyboardMapping Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal First As Long, ByVal PerKey As Long, _
    ByVal Syms As LongPtr, ByVal Count As Long) As Long
Private Declare Function XkbGetState Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Device As Long, ByVal State As LongPtr) As Long
Private Declare Function XkbLockModifiers Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Device As Long, ByVal Which As Long, ByVal Values As Long) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Code As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private Declare Function pthread_detach Lib "libc.so.6" (ByVal Thread As LongPtr) As Long

Private Const X_KEY As Long = 256                   ' + a key code of X: the keys that SysCharKey gives
Private Const FIRST_CODE As Long = 8
Private Const CODES As Long = 248
Private Const LENT_TIME As Long = 2000              ' how long a spare key keeps a character after its last use
Private Const END_TIME As Long = 500                ' and at the end of the program

' X's names of the virtual keys that are the same on every keyboard.
Private Const SYMS As String = "|3 FF6B|8 FF08|9 FF09|12 FF0B|13 FF0D|16 FFE1|17 FFE3|18 FFE9|20 FFE5|21 FF31|23 FF38|24 FF39|25 FF34|27 FF1B|" & _
    "28 FF23|29 FF22|31 FF7E|33 FF55|34 FF56|35 FF57|36 FF50|37 FF51|38 FF52|39 FF53|40 FF54|44 FF61|45 FF63|46 FFFF|47 FF6A|144 FF7F|145 FF14|"
' X's older numbers of letters, each with the character it is, for keyboards that use them (all others are the character, or it + 1000000 hex).
Private Const LATIN_SYMS As String = "|1A1 104|1A3 141|1A5 13D|1A6 15A|1A9 160|1AA 15E|1AB 164|1AC 179|1AE 17D|1AF 17B|1B1 105|1B3 142|1B5 13E|" & _
    "1B6 15B|1B9 161|1BA 15F|1BB 165|1BC 17A|1BE 17E|1BF 17C|1C0 154|1C3 102|1C5 139|1C6 106|1C8 10C|1CA 118|1CC 11A|1CF 10E|1D0 110|1D1 143|" & _
    "1D2 147|1D5 150|1D8 158|1D9 16E|1DB 170|1DE 162|1E0 155|1E3 103|1E5 13A|1E6 107|1E8 10D|1EA 119|1EC 11B|1EF 10F|1F0 111|1F1 144|1F2 148|" & _
    "1F5 151|1F8 159|1F9 16F|1FB 171|1FE 163|2A1 126|2A6 124|2A9 130|2AB 11E|2AC 134|2B1 127|2B6 125|2B9 131|2BB 11F|2BC 135|2C5 10A|2C6 108|" & _
    "2D5 120|2D8 11C|2DD 16C|2DE 15C|2E5 10B|2E6 109|2F5 121|2F8 11D|2FD 16D|2FE 15D|3A3 156|3A5 128|3A6 13B|3AA 112|3AB 122|3AC 166|3B3 157|" & _
    "3B5 129|3B6 13C|3BA 113|3BB 123|3BC 167|3BD 14A|3BF 14B|3C0 100|3C7 12E|3CC 116|3CF 12A|3D1 145|3D2 14C|3D3 136|3D9 172|3DD 168|3DE 16A|" & _
    "3E0 101|3E7 12F|3EC 117|3EF 12B|3F1 146|3F2 14D|3F3 137|3F9 173|3FD 169|3FE 16B|13BC 152|13BD 153|13BE 178|"
Private Const CYRILLIC As String = "44E43043144643443544443344543843943A43B43C43D43E43F44F44044144244343643244C44B43744844D44944744A"
Private Const CYRILLIC_MORE As String = "45245345145445545645745845945A45B45C49145E45F"
Private Const GREEK_MORE As String = "38638838938A3AA00038C38E3AB00038F" & "000000000000000" & "3AC3AD3AE3AF3CA3903CC3CD3CB3B03CE"

Private Lock As LongLong                            ' guards Lent and what follows
Private Lent(0 To 255) As Long                      ' the X names that spare keys have for a moment, by key code
Private LentAt As LongLong                          ' when they were used last
Private IsTidying As Boolean                        ' a thread waits to take them back

' The connection for the keys. Error 5 without an X server.
Public Function SysKeyLayout() As LongLong
    XLib.XInitThreads
    If ProjectCarried Then SysKeyLayout = XLib.XOpened() Else SysKeyLayout = XLib.XOpenDisplay(0)
    If SysKeyLayout = 0 Then Err.Raise 5, , "No connection to the X server (DISPLAY)"
    XLib.XSetErrorHandler AddressOf Failed
End Function

' (a window that another program closed meanwhile; Xlib would end the program)
Private Function Failed(ByVal Dpy As LongPtr, ByVal Ev As LongPtr) As Long
End Function

Public Sub SysKeyDone(ByVal Layout As LongLong)
    If ProjectCarried Then XLib.XClosed Layout Else XCloseDisplay Layout
End Sub

' The language of the user's texts, as "da_DK.UTF-8".
Public Function SysTongue() As String
    SysTongue = SysEnvironment("LC_ALL")
    If SysTongue = "" Then SysTongue = SysEnvironment("LC_MESSAGES")
    If SysTongue = "" Then SysTongue = SysEnvironment("LANG")
End Function

' The user's language, as Windows numbers them: 17 Japanese, 18 Korean.
Public Function SysKeyTongue() As Long
    Select Case Left$(SysTongue(), 2)
    Case "ja": SysKeyTongue = 17
    Case "ko": SysKeyTongue = 18
    End Select
End Function

' The key that gives a character and what is held with it (1 Shift, 2 Ctrl, 4 Alt); 0 for one that has no key of its own, or only one
' together with AltGr.
Public Function SysCharKey(ByVal Unit As Long, ByVal Layout As LongLong, ByRef Held As Long) As Long
    Dim c As Long, level As Long
    Select Case Unit
    Case 8, 9, 13, 27: SysCharKey = Unit: Exit Function
    Case 10: SysCharKey = 13: Held = 2: Exit Function
    End Select
    If Unit < 32 Then Exit Function
    c = CodeOf(Layout, Unit, 1, level)
    If c = 0 Then Exit Function
    Held = level
    SysCharKey = X_KEY + c
End Function

' The group of keys in use (the language that is switched to).
Private Function GroupNow(ByVal Dpy As LongLong) As Long
    Dim s(0 To 3) As LongLong
    XkbGetState Dpy, 256, VarPtr(s(0))
    GroupNow = MemByte(VarPtr(s(0)))
End Function

' The key code for a character, and its level: 0 plain, 1 Shift, 2 AltGr, 3 both. 0: no key up to level Most gives it.
Private Function CodeOf(ByVal Dpy As LongLong, ByVal Char As Long, ByVal Most As Long, ByRef Level As Long) As Long
    Dim c As Long, g As Long
    g = GroupNow(Dpy)
    For Level = 0 To Most
        For c = FIRST_CODE To 255
            If CharOf(XLib.XkbKeycodeToKeysym(Dpy, c, g, Level)) = Char Then CodeOf = c: Exit Function
        Next
    Next
End Function

' The character that a name of X means, 0 for none.
Private Function CharOf(ByVal Sym As LongLong) As Long
    Dim i As Long
    Select Case Sym
    Case 32 To 126, 160 To 255, &H20A0& To &H20AF&: CharOf = Sym
    Case &H1000100 To &H110FFFF: CharOf = Sym - &H1000000
    Case &H1A1 To &H3FE, &H13BC To &H13BE
        i = InStr(1, LATIN_SYMS, "|" & Hex$(Sym) & " ")
        If i > 0 Then CharOf = Val("&H" & Mid$(LATIN_SYMS, i + Len(Hex$(Sym)) + 2, 3))
    Case &H5AC To &H5F2: CharOf = Sym - &H5A0 + &H600                      ' Arabic
    Case &H6A1 To &H6AF: CharOf = InList(CYRILLIC_MORE, Sym - &H6A1)
    Case &H6B1 To &H6BF
        CharOf = InList(CYRILLIC_MORE, Sym - &H6B1)
        CharOf = CharOf - IIf(CharOf = &H491, 1, 80)
    Case &H6C0 To &H6DF: CharOf = InList(CYRILLIC, Sym - &H6C0)
    Case &H6E0 To &H6FF: CharOf = InList(CYRILLIC, Sym - &H6E0) - 32
    Case &H7A1 To &H7BB: CharOf = InList(GREEK_MORE, Sym - &H7A1)
    Case &H7C1 To &H7D9
        CharOf = Sym - &H7C1 + &H391
        If Sym = &H7D2 Then CharOf = &H3A3
    Case &H7E1 To &H7F9
        CharOf = Sym - &H7E1 + &H3B1
        If Sym = &H7F2 Then CharOf = &H3C3
        If Sym = &H7F3 Then CharOf = &H3C2
    Case &HCE0 To &HCFA: CharOf = Sym - &HCE0 + &H5D0                      ' Hebrew
    Case &HDA1 To &HDF9: CharOf = Sym - &HDA0 + &HE00                      ' Thai
    End Select
End Function

Private Function InList(List As String, ByVal Which As Long) As Long
    InList = Val("&H" & Mid$(List, Which * 3 + 1, 3))
End Function

' Sends all of it at once. Caps Lock is off while text is typed; it, Num Lock and Scroll Lock are afterwards as they were.
Public Sub SysSendKeys(ByRef Q As KeyList)
    Dim d As LongLong, i As LongLong, s(0 To 3) As LongLong, locked As Long, codes() As Long, k As Long, u As Long, altGr As Long, level As Long
    If Q.Count = 0 Then Exit Sub
    d = Q.Layout
    altGr = XKeysymToKeycode(d, &HFE03&)                                  ' ISO_Level3_Shift
    ' first the key codes, as spare keys may have to get characters
    ReDim codes(0 To Q.Count - 1)
    SysLockEnter Lock
#If LockCheck Then
    LockOuter
#End If
    On Error GoTo Wrong
    LentAt = SysMilliseconds()
    For i = 0 To Q.Count - 1
        k = Q.Keys(i)
        If k < KEY_CHAR Then
            codes(i) = KeyCode(d, k And 65535, level) + level * 65536
        ElseIf i > 0 And (k And &HFC00&) = &HDC00& Then
            codes(i) = 0                                                  ' (it went with the one before)
        Else
            u = k And 65535
            If (u And &HFC00&) = &HD800& And i < Q.Count - 1 Then
                If (Q.Keys(i + 1) And &HFC00&) = &HDC00& Then u = (u - &HD800&) * 1024 + (Q.Keys(i + 1) And 1023) + 65536
            End If
            level = 0
            If u < 32 Then u = 0
            If altGr <> 0 And u <> 0 Then codes(i) = CodeOf(d, u, 3, level)
            If codes(i) = 0 And u <> 0 Then codes(i) = SpareFor(d, IIf(u < 256, u, u + &H1000000)): level = 0
            codes(i) = codes(i) + level * 65536
        End If
    Next
    XkbGetState d, 256, VarPtr(s(0))
    locked = MemByte(VarPtr(s(0)) + 9)
    XkbLockModifiers d, 256, 2, 0
    For i = 0 To Q.Count - 1
        k = codes(i) And 255
        level = codes(i) \ 65536
        If k <> 0 Then
            If Q.Keys(i) >= KEY_CHAR Then
                If (level And 2) <> 0 Then XTestFakeKeyEvent d, altGr, 1, 0
                If (level And 1) <> 0 Then XTestFakeKeyEvent d, XKeysymToKeycode(d, &HFFE1&), 1, 0
                XTestFakeKeyEvent d, k, 1, 0
                XTestFakeKeyEvent d, k, 0, 0
                If (level And 1) <> 0 Then XTestFakeKeyEvent d, XKeysymToKeycode(d, &HFFE1&), 0, 0
                If (level And 2) <> 0 Then XTestFakeKeyEvent d, altGr, 0, 0
            Else
                XTestFakeKeyEvent d, k, IIf((Q.Keys(i) And KEY_UP) <> 0, 0, 1), 0
            End If
        End If
    Next
    XkbLockModifiers d, 256, 255, locked
    XLib.XSync d, 0
    LentAt = SysMilliseconds()
    SysLockLeave Lock
    Exit Sub
Wrong:
    k = Err.Number
    SysLockLeave Lock
    RaiseNumber k
End Sub

' The key code of a key of the list.
Private Function KeyCode(ByVal Dpy As LongLong, ByVal Key As Long, ByRef Level As Long) As Long
    Dim i As Long, sym As LongLong
    Level = 0
    If Key >= X_KEY Then KeyCode = Key - X_KEY: Exit Function
    If Key >= 112 And Key <= 127 Then
        sym = &HFFBE& + Key - 112
    Else
        i = InStr(1, SYMS, "|" & Key & " ")
        If i = 0 Then Exit Function
        sym = Val("&H" & Mid$(SYMS, i + Len(CStr(Key)) + 2, 4) & "&")
    End If
    KeyCode = XKeysymToKeycode(Dpy, sym)
    If KeyCode <> 0 Then If XLib.XkbKeycodeToKeysym(Dpy, KeyCode, 0, 0) <> sym And Key <> 44 Then KeyCode = 0
    If KeyCode = 0 Then KeyCode = SpareFor(Dpy, sym)
End Function

' A key that nothing is written on gets the name for a moment: programs read the new keyboard before they see the key. Error 17 when there
' are not enough of them.
Private Function SpareFor(ByVal Dpy As LongLong, ByVal Sym As LongLong) As Long
    Dim map As LongLong, per As Long, c As Long, i As Long, isFree As Boolean, id As LongLong
    map = XGetKeyboardMapping(Dpy, FIRST_CODE, CODES, per)
    For c = FIRST_CODE To 255
        If Lent(c) = Sym Then If MemLongLong(map + CLngLng(c - FIRST_CODE) * per * 8) = Sym Then SpareFor = c: XLib.XFree map: Exit Function
    Next
    For c = 255 To FIRST_CODE Step -1
        isFree = True
        For i = 0 To per - 1
            If MemLongLong(map + (CLngLng(c - FIRST_CODE) * per + i) * 8) <> 0 Then isFree = False: Exit For
        Next
        If isFree Then SpareFor = c: Exit For
    Next
    XLib.XFree map
    If SpareFor = 0 Then RaiseNumber 17
    XChangeKeyboardMapping Dpy, SpareFor, 1, VarPtr(Sym), 1
    XLib.XSync Dpy, 0
    Lent(SpareFor) = Sym
    BeforeExit = AddressOf KeysBack
    If Not IsTidying Then
        id = SysThreadCreate(AddressOf TakeBack, 0)
        If id <> 0 Then IsTidying = True: pthread_detach id
    End If
End Function

' A thread of its own: the spare keys are empty again some time after their last use. (Not at once: the program that gets the keys asks
' the server what is on them when it comes to read them.)
Private Function TakeBack(ByVal Unused As LongPtr) As LongPtr
    WaitAndEmpty LENT_TIME
End Function

' The end of the program (SysLin.BeforeExit).
Private Function KeysBack(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    WaitAndEmpty END_TIME
End Function

Private Sub WaitAndEmpty(ByVal Time As Long)
    Dim wait As LongLong, d As LongLong, c As Long, k As LongLong, none As LongLong
    Do
        SysLockEnter Lock
#If LockCheck Then
        LockOuter
#End If
        wait = LentAt + Time - SysMilliseconds()
        If wait <= 0 Or Not IsTidying Then Exit Do
        SysLockLeave Lock
        k = 0
        SysWaitWhile VarPtr(k), 0, wait
    Loop
    If ProjectCarried Then
        If IsTidying Then d = XLib.XOpened()
    Else
        If IsTidying Then d = XLib.XOpenDisplay(0)
    End If
    For c = FIRST_CODE To 255
        If Lent(c) <> 0 Then
            ' (unless the keyboard was set anew meanwhile)
            If d <> 0 Then If XLib.XkbKeycodeToKeysym(d, c, 0, 0) = Lent(c) Then XChangeKeyboardMapping d, c, 1, VarPtr(none), 1
            Lent(c) = 0
        End If
    Next
    If ProjectCarried Then
        If d <> 0 Then XLib.XClosed d
    Else
        If d <> 0 Then XCloseDisplay d
    End If
    IsTidying = False
    SysLockLeave Lock
End Sub
