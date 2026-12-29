Attribute VB_Name = "InputMethods"
' Text that is made with an input method (Chinese, Japanese, Korean): what X tells of it (XIM) becomes Windows' messages, WM_IME_STARTCOMPOSITION 269,
' WM_IME_COMPOSITION 271 and WM_IME_ENDCOMPOSITION 270. A text box shows the text in its own text (EditState); for other windows it is shown here, in a
' small window of its own at the place that the program gave. The input method calls while libX11 works: what it says is kept, and told by Tell1.
Option Explicit

Private Declare Function XGetIMValues Lib "libX11.so.6" (ByVal Im As LongPtr, ParamArray More() As Variant) As LongPtr
Private Declare Function XVaCreateNestedList Lib "libX11.so.6" (ByVal Unused As Long, ParamArray More() As Variant) As LongPtr
Private Declare Function XSetICValues Lib "libX11.so.6" (ByVal Ic As LongPtr, ParamArray More() As Variant) As LongPtr
Private Declare Function Xutf8ResetIC Lib "libX11.so.6" (ByVal Ic As LongPtr) As LongPtr

Private Const WITH_CALLS As Long = &H402             ' XIMPreeditCallbacks, XIMStatusNothing
Private Const PLAIN As Long = &H408                  ' XIMPreeditNothing, XIMStatusNothing
Private Const END_CLOCK As LongLong = 1431655768

Private PerThread mStyle As Long                     ' 0: not asked yet
Private PerThread mCode() As Long                    ' the text in the making, as the input method has it: a character in each
Private PerThread mCount As Long
Private PerThread mCaret As Long                     ' before which of them the caret stands
Private PerThread mIsNew As Boolean                  ' it changed since it was told
Private PerThread mWindow As LongLong                ' the program has been told of a text for this window, 0: of none
Private PerThread mPart As String                    ' what CompositionPart gives: the text in the making, or
Private PerThread mResult As String                  ' the text that came of it
Private PerThread mCursor As Long
Private PerThread mSettled As String                 ' SettleComposition typed this: an input method that types it too is late
Private PerThread mSettledAt As LongLong
Private PerThread mAt(0 To 1) As Long                ' where a window shows it that is no text box
Private PerThread mAtWindow As LongLong
Private PerThread mFont As LongLong
Private PerThread mBox As LongLong                   ' the window that shows it

' ---------------------------------------------------------------- the connection to the input method

' A top window's own input context.
Public Function NewInput(ByVal Window As LongLong) As LongLong
    Dim n(0 To 7) As LongLong, c(0 To 7) As LongLong, i As Long, list As LongLong
    If mStyle = 0 Then AskStyles
    n(0) = NameOf("inputStyle"): n(1) = NameOf("clientWindow"): n(2) = NameOf("focusWindow")
    If mStyle = PLAIN Then
        NewInput = XLib.XCreateIC(Im, n(0), CLngLng(PLAIN), n(1), Window, n(2), Window, 0^)
    Else
        n(3) = NameOf("preeditAttributes")
        n(4) = NameOf("preeditStartCallback"): n(5) = NameOf("preeditDoneCallback")
        n(6) = NameOf("preeditDrawCallback"): n(7) = NameOf("preeditCaretCallback")
        c(1) = AddressOf Started: c(3) = AddressOf Done: c(5) = AddressOf Drawn: c(7) = AddressOf CaretMoved      ' XIMCallback: a value, the procedure
        list = XVaCreateNestedList(0, n(4), VarPtr(c(0)), n(5), VarPtr(c(2)), n(6), VarPtr(c(4)), n(7), VarPtr(c(6)), 0^)
        NewInput = XLib.XCreateIC(Im, n(0), CLngLng(WITH_CALLS), n(1), Window, n(2), Window, n(3), list, 0^)
        XLib.XFree list
    End If
    For i = 0 To 7
        If n(i) <> 0 Then MemFree n(i)
    Next
End Function

Private Function NameOf(ByVal Text As String) As LongLong
    Dim n As LongLong
    NameOf = Utf8Of(Text, n)
End Function

Private Sub AskStyles()
    Dim p As LongLong, name As LongLong, i As Long
    mStyle = PLAIN
    name = NameOf("queryInputStyle")
    If XGetIMValues(Im, name, VarPtr(p), 0^) = 0 And p <> 0 Then
        For i = 0 To (MemInteger(p) And 65535) - 1
            If MemLongLong(MemLongLong(p + 8) + i * 8) = WITH_CALLS Then mStyle = WITH_CALLS
        Next
        XLib.XFree p
    End If
    MemFree name
End Sub

' ---------------------------------------------------------------- what the input method calls

Private Function Started(ByVal Ic As LongLong, ByVal Mine As LongLong, ByVal What As LongLong) As Long
    mCount = 0: mCaret = 0
    Started = -1                                     ' (as long as it likes)
End Function

Private Sub Done(ByVal Ic As LongLong, ByVal Mine As LongLong, ByVal What As LongLong)
    mCount = 0: mCaret = 0: mIsNew = True
End Sub

' XIMPreeditDrawCallbackStruct: the caret, where the change is, how much goes, and the text for it, 0 for none.
Private Sub Drawn(ByVal Ic As LongLong, ByVal Mine As LongLong, ByVal What As LongLong)
    Dim t As LongLong, s As LongLong, at As Long, gone As Long, n As Long, i As Long, code() As Long, all As Long
    mCaret = MemLong(What)
    at = MemLong(What + 4): gone = MemLong(What + 8)
    t = MemLongLong(What + 16)
    mIsNew = True
    If t <> 0 Then
        ' XIMText: how many characters, how they look, are they wide, where they are (0: only the look changed)
        n = MemInteger(t) And 65535
        s = MemLongLong(t + 24)
        If s = 0 Then Exit Sub
        ReDim code(0 To n)
        If MemLong(t + 16) <> 0 Then
            For i = 0 To n - 1: code(i) = MemLong(s + i * 4): Next
        Else
            ReadCodes s, code, n
        End If
    End If
    If at > mCount Then at = mCount
    If gone > mCount - at Then gone = mCount - at
    all = mCount - gone + n
    ReDim fresh(0 To all) As Long
    For i = 0 To at - 1: fresh(i) = mCode(i): Next
    For i = 0 To n - 1: fresh(at + i) = code(i): Next
    For i = at + gone To mCount - 1: fresh(i - gone + n) = mCode(i): Next
    mCode = fresh
    mCount = all
End Sub

' The characters of a UTF-8 text; N becomes their number.
Private Sub ReadCodes(ByVal P As LongLong, Code() As Long, ByRef N As Long)
    Dim i As Long, b As Long, k As Long
    For i = 0 To N - 1
        b = MemByte(P)
        If b = 0 Then Exit For
        P = P + 1
        If b >= 240 Then
            b = b And 7: k = 3
        ElseIf b >= 224 Then
            b = b And 15: k = 2
        ElseIf b >= 192 Then
            b = b And 31: k = 1
        Else
            k = 0
        End If
        Do While k > 0
            b = b * 64 + (MemByte(P) And 63): P = P + 1: k = k - 1
        Loop
        Code(i) = b
    Next
    N = i
End Sub

' XIMPreeditCaretCallbackStruct: the place, which way, how it looks. The new place is given back.
Private Sub CaretMoved(ByVal Ic As LongLong, ByVal Mine As LongLong, ByVal What As LongLong)
    Select Case MemLong(What + 4)
    Case 0, 6: mCaret = mCaret + 1                   ' XIMForwardChar, XIMForwardWord
    Case 1, 7: mCaret = mCaret - 1
    Case 8: mCaret = 0                               ' XIMLineStart
    Case 9: mCaret = mCount
    Case 10: mCaret = MemLong(What)                  ' XIMAbsolutePosition
    End Select
    If mCaret < 0 Then mCaret = 0
    If mCaret > mCount Then mCaret = mCount
    MemLong(What) = mCaret
    mIsNew = True
End Sub

' ---------------------------------------------------------------- what the program is told

Private Function TextNow(ByVal Count As Long) As String
    Dim i As Long, c As Long
    If Count > mCount Then Count = mCount
    For i = 0 To Count - 1
        c = mCode(i)
        If c >= 65536 Then
            TextNow = TextNow & ChrW$(&HD800& + (c - 65536) \ 1024) & ChrW$(&HDC00& + (c And 1023))
        Else
            TextNow = TextNow & ChrW$(c)
        End If
    Next
End Function

' After every event of X.
Public Sub TellComposition()
    If Not mIsNew Then Exit Sub
    mIsNew = False
    If mCount = 0 Then
        If mWindow = 0 Then Exit Sub
        StartClock mWindow, END_CLOCK, 50, AddressOf NothingCame         ' (what came of it may follow at once, or never)
        Exit Sub
    End If
    If WinOf(FocusWnd) Is Nothing Then Exit Sub      ' (in a window of another module only what came of it appears: Embeds)
    If mWindow <> 0 Then StopClock mWindow, END_CLOCK
    mPart = TextNow(mCount): mCursor = Len(TextNow(mCaret))
    If mWindow = 0 Then
        mWindow = FocusWnd
        Say 269, 0
    End If
    Say 271, &H188                                   ' GCS_COMPSTR, GCS_CURSORPOS, GCS_DELTASTART
    PutSpot
End Sub

Private Sub NothingCame(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    StopClock hWnd, END_CLOCK
    If mWindow = 0 Or mCount > 0 Then Exit Sub
    mPart = "": mCursor = 0
    Say 271, 8
    Finish
End Sub

Private Sub Finish()
    StopClock mWindow, END_CLOCK
    Say 270, 0
    mWindow = 0: mPart = "": mResult = ""
End Sub

Private Sub Say(ByVal Msg As Long, ByVal Flags As Long)
    Dim w As WinData, c As Long
    Set w = WinOf(mWindow)
    If w Is Nothing Then Exit Sub
    If (Flags And &H800) <> 0 And mResult <> "" Then c = AscW(mResult) And 65535
    If (Flags And 8) <> 0 And mPart <> "" Then c = AscW(mPart) And 65535
    SendTo w, Msg, c, Flags
End Sub

' The input method gives a text. False: nothing was in the making, it is like typed characters.
Public Function Committed(ByVal Text As String) As Boolean
    If mSettled <> "" Then
        If mSettled = Text And SysMilliseconds() - mSettledAt < 300 Then Committed = True
        mSettled = ""
        If Committed Then Exit Function
    End If
    If mWindow = 0 Then Exit Function
    Committed = True
    mResult = Text: mPart = "": mCursor = 0
    Say 271, &H800                                   ' GCS_RESULTSTR
    Finish
End Function

' The focus goes elsewhere, or the user clicked: what is in the making stays as it is.
Public Sub SettleComposition()
    Dim s As String, w As WinData, p As LongLong
    If mWindow = 0 Then Exit Sub
    s = mPart
    Set w = WinOf(mWindow)
    If Not w Is Nothing Then Set w = TopOf(w)
    If Not w Is Nothing Then If w.Input <> 0 Then p = Xutf8ResetIC(w.Input)
    If p <> 0 Then XLib.XFree p
    mCount = 0: mCaret = 0: mIsNew = False
    mSettled = ""
    If s = "" Then Finish: Exit Sub
    Committed s
    mSettled = s: mSettledAt = SysMilliseconds()
End Sub

' ---------------------------------------------------------------- what the messages ask

' GCS_COMPSTR 8, GCS_RESULTSTR &H800
Public Function PartOf(ByVal What As Long) As String
    If What = 8 Then PartOf = mPart Else PartOf = mResult
End Function

Public Function CaretInPart() As Long
    CaretInPart = mCursor
End Function

' Where the text of the window that has the focus goes, and in which font.
Public Sub PlaceComposition(ByVal X As Long, ByVal Y As Long, ByVal Font As LongLong)
    mAt(0) = X: mAt(1) = Y: mAtWindow = FocusWnd: mFont = Font
End Sub

' The input method shows its list there: below the caret.
Private Sub PutSpot()
    Dim w As WinData, t As WinData, p(0 To 1) As Long, spot As Long, n(0 To 1) As LongLong, list As LongLong, x As Long, y As Long, tm(0 To 14) As Long
    Set w = WinOf(FocusWnd)
    If w Is Nothing Or mStyle <> WITH_CALLS Then Exit Sub
    Set t = TopOf(w)
    If t.Input = 0 Then Exit Sub
    If mAtWindow = w.Handle Then p(0) = mAt(0): p(1) = mAt(1) Else Win32.GetCaretPos VarPtr(p(0))
    FontHeight w, tm
    ClientPlace w, x, y
    p(0) = p(0) + x: p(1) = p(1) + y + tm(0)
    ClientPlace t, x, y
    MemInteger(VarPtr(spot)) = p(0) - x: MemInteger(VarPtr(spot) + 2) = p(1) - y         ' XPoint
    n(0) = NameOf("spotLocation"): n(1) = NameOf("preeditAttributes")
    list = XVaCreateNestedList(0, n(0), VarPtr(spot), 0^)
    XSetICValues t.Input, n(1), list, 0^
    XLib.XFree list
    MemFree n(0): MemFree n(1)
End Sub

Private Function FontOf(ByVal w As WinData) As LongLong
    If mAtWindow = w.Handle Then FontOf = mFont Else FontOf = SendTo(w, 49, 0, 0)
    If FontOf = 0 Then FontOf = Gdi.GetStockObject(17)            ' DEFAULT_GUI_FONT
End Function

Private Sub FontHeight(ByVal w As WinData, Tm() As Long)
    Dim dc As LongLong, old As LongLong
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, FontOf(w))
    Win32.GetTextMetricsW dc, VarPtr(Tm(0))
    Win32.SelectObject dc, old
    Win32.ReleaseDC 0, dc
End Sub

' ---------------------------------------------------------------- the window that shows it

' Nobody dealt with one of the messages (WinProc.PlainProc).
Public Sub PlainComposition(ByVal w As WinData, ByVal Msg As Long, ByVal L As LongLong)
    Dim i As Long, s As String
    If Msg = 271 And (L And &H800) <> 0 Then
        s = mResult
        For i = 1 To Len(s)
            If w.Handle <> 0 Then SendTo w, 258, AscW(Mid$(s, i, 1)) And 65535, 1       ' (now: the next text may begin at once)
        Next
    End If
    If Msg = 271 And mPart <> "" Then ShowBox w Else If mBox <> 0 Then Win32.ShowWindow mBox, 0
End Sub

Private Sub ShowBox(ByVal w As WinData)
    Dim dc As LongLong, old As LongLong, size(0 To 1) As Long, p(0 To 1) As Long, x As Long, y As Long, name As String
    If mBox <> 0 Then If WinOf(mBox) Is Nothing Then mBox = 0
    If mBox = 0 Then
        name = "UBE.Composition"
        AddKind name, AddressOf BoxProc, 0, Win32.LoadCursorW(0, 32512), 0
        mBox = Win32.CreateWindowExW(&H8000088, StrPtr(name), 0, &H80000000, 0, 0, 1, 1, 0, 0, 0, 0)       ' WS_EX_NOACTIVATE, _TOOLWINDOW, _TOPMOST
    End If
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, FontOf(w))
    Win32.GetTextExtentPoint32W dc, StrPtr(mPart), Len(mPart), VarPtr(size(0))
    Win32.SelectObject dc, old
    Win32.ReleaseDC 0, dc
    If mAtWindow = w.Handle Then p(0) = mAt(0): p(1) = mAt(1)
    ClientPlace w, x, y
    Win32.SetWindowPos mBox, -1, p(0) + x, p(1) + y, size(0) + 1, size(1), &H250                         ' SWP_NOACTIVATE, _SHOWWINDOW, _NOOWNERZORDER
    Win32.InvalidateRect mBox, 0, 1
End Sub

Private Function BoxProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
    Dim ps(0 To 8) As LongLong, r(0 To 3) As Long, w As WinData, dc As LongLong, old As LongLong, size(0 To 1) As Long, s As String
    Select Case Msg
    Case 20: BoxProc = 1
    Case 132: BoxProc = -1                           ' WM_NCHITTEST: HTTRANSPARENT
    Case 15
        dc = Win32.BeginPaint(hWnd, VarPtr(ps(0)))
        Win32.GetClientRect hWnd, VarPtr(r(0))
        Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(5)
        Set w = WinOf(mWindow)
        If Not w Is Nothing Then
            old = Win32.SelectObject(dc, FontOf(w))
            Win32.SetTextColor dc, Win32.GetSysColor(8)
            Win32.SetBkMode dc, 1
            Win32.TextOutW dc, 0, 0, StrPtr(mPart), Len(mPart)
            s = Left$(mPart, mCursor)
            Win32.GetTextExtentPoint32W dc, StrPtr(s), Len(s), VarPtr(size(0))
            Win32.SelectObject dc, old
            r(1) = r(3) - 1
            Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(8)                    ' the line under it
            r(1) = 0: r(0) = size(0): r(2) = r(0) + 1
            Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(8)                    ' the caret
        End If
        Win32.EndPaint hWnd, VarPtr(ps(0))
    Case Else: BoxProc = PlainProc(hWnd, Msg, A, B)
    End Select
End Function
