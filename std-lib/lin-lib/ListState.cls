VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ListState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One window of Windows' kind LISTBOX or COMBOLBOX: its items and what it does with a message.
Option Explicit

Private Const LB_ERR As Long = -1
Private Const LB_ERRSPACE As Long = -2

Private mWnd As LongLong
Private mHost As LongLong         ' the window that is told: the parent, or the combo box
Private mCombo As Boolean
Private mDrops As Boolean         ' the list of a combo box that drops down
Private mStyle As Long
Private mItems As ListItems
Private mMulti As Long            ' 1 LBS_MULTIPLESEL, 2 LBS_EXTENDEDSEL
Private mDraws As Long            ' who draws: 0 this, 1 the parent, 2 the parent with a height for each item
Private mTexts As Boolean         ' the items are texts
Private mColumns As Boolean       ' LBS_MULTICOLUMN
Private mFont As LongLong
Private mHigh As Long             ' the height of an item
Private mWide As Long             ' the width of a column
Private mLetter As Long           ' the average width of a letter
Private mExtent As Long           ' LB_SETHORIZONTALEXTENT
Private mWasWide As Boolean      ' it was set
Private mX As Long                ' how far it is scrolled to the right; from right to left: to the left
Private mTop As Long
Private mSel As Long              ' the chosen item, or -1; where several can be, the one that was chosen last
Private mCaret As Long
Private mAnchor As Long
Private mHasFocus As Boolean
Private mQuiet As Boolean         ' WM_SETREDRAW 0
Private mStale As Boolean         ' something changed since then
Private mTabs As LongLong         ' the tab stops, in pixels: an address
Private mTabCount As Long
Private mLocale As Long
Private mHeld As Boolean          ' the mouse button is held on it
Private mMouseX As Long           ' where the mouse was last
Private mMouseY As Long
Private mFill As Boolean         ' extended: what the items from the anchor to the caret become
Private mKeeps As Boolean        ' and the others stay as they are
Private mAdds As Boolean          ' F8
Private mTurned As Long          ' what is left of the turns of the mouse wheel
Private mTyped As String          ' sorted: what was typed, and how many letters of that count
Private mLetters As Long

' ---------------------------------------------------------------- the start

Friend Sub Start(ByVal hWnd As LongLong, ByVal Place As LongLong)
    Dim n As Long
    mWnd = hWnd
    mStyle = MemLong(Place + 48)                   ' CREATESTRUCT
    mHost = MemLongLong(Place + 24)
    mCombo = (mStyle And &H8000&) <> 0
    If mCombo Then mHost = MemLongLong(Place): mDrops = mStyle < 0             ' (WS_POPUP)
    Set mItems = New ListItems
    If (mStyle And &H800) <> 0 Then mMulti = 2 Else If (mStyle And 8) <> 0 Then mMulti = 1
    If (mStyle And &H10) <> 0 Then mDraws = 1
    If (mStyle And &H20) <> 0 Then mDraws = 2: mStyle = mStyle Or 256      ' (no whole items then)
    mTexts = mDraws = 0 Or (mStyle And &H40) <> 0
    mColumns = (mStyle And &H200) <> 0
    If mColumns Then mStyle = mStyle And Not &H200000
    mSel = -1: mAnchor = -1
    mLocale = 1024                                 ' (the user's)
    ' (a bar at the bottom comes when it is needed)
    n = IIf(mColumns, &H200000, IIf((mStyle And &H301000) = &H300000, &H100000, 0))
    If n <> 0 Then Win32.SetWindowLongPtrW hWnd, -16, Win32.GetWindowLongPtrW(hWnd, -16) And Not n
End Sub

Private Sub Tell(ByVal Code As Long)
    If (mStyle And 1) <> 0 Then TellAlways Code
End Sub

Private Sub TellAlways(ByVal Code As Long)
    Win32.SendMessageW mHost, 273, IdOf() Or CLngLng(Code And 65535) * 65536, mWnd      ' WM_COMMAND
End Sub

Private Function IdOf() As Long
    IdOf = Win32.GetWindowLongPtrW(mWnd, -12) And 65535
End Function

' The height of a line and the width of a column in the font.
Private Sub Measure()
    Dim tm(0 To 14) As Long, size As LongLong, dc As LongLong, old As LongLong
    dc = Win32.GetDC(mWnd)
    If mFont <> 0 Then old = Win32.SelectObject(dc, mFont)
    Win32.GetTextMetricsW dc, VarPtr(tm(0))
    Win32.GetTextExtentPoint32W dc, StrPtr("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"), 52, VarPtr(size)
    mLetter = ((size And &HFFFFFFFF^) \ 26 + 1) \ 2
    If mFont <> 0 Then Win32.SelectObject dc, old
    Win32.ReleaseDC mWnd, dc
    If mDraws = 0 Or mHigh = 0 Then mHigh = tm(0)
    If mWide = 0 Then mWide = mLetter * 15
End Sub

' WM_MEASUREITEM: how high the parent wants an item, or all of them.
Private Function AskHeight(ByVal At As Long, ByVal Data As LongLong) As Long
    Dim m(0 To 3) As LongLong
    MemLong(VarPtr(m(0))) = IIf(mCombo, 3, 2)
    MemLong(VarPtr(m(0)) + 4) = IdOf()
    MemLong(VarPtr(m(1))) = At
    MemLong(VarPtr(m(2))) = mHigh
    m(3) = Data
    Win32.SendMessageW mHost, 44, IdOf(), VarPtr(m(0))
    AskHeight = MemLong(VarPtr(m(2)))
End Function

' ---------------------------------------------------------------- the messages

Friend Function Message(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim n As Long
    If mDrops Then
        Select Case Msg
        Case 512 To 515: Dropped Msg, SignedWord(L), SignedWord(L \ 65536): Exit Function
        Case 33: Message = 3: Exit Function        ' WM_MOUSEACTIVATE: MA_NOACTIVATE
        Case 24: If W = 0 And mHeld Then mHeld = False: Win32.KillTimer mWnd, 65534        ' WM_SHOWWINDOW
        End Select
    End If
    Select Case Msg
    Case &H180 To &H1B2: Message = ListMessage(Msg, W, L)
    Case 15, 792                                   ' WM_PAINT, WM_PRINTCLIENT
        PaintAll W
    Case 20                                        ' WM_ERASEBKGND
        If Not mQuiet Then Erase1 W
        Message = 1
    Case 1                                         ' WM_CREATE
        Measure
        If mDraws = 1 Then mHigh = AskHeight(0, 0)
        Bars
    Case 5: Sized
    Case 7                                         ' WM_SETFOCUS
        mHasFocus = True
        ForgetTurns
        CaretAgain
        TellAlways 4
    Case 8                                         ' WM_KILLFOCUS
        mAdds = False
        If mHeld Then Released True
        ForgetTyped
        ForgetTurns
        CaretAgain
        mHasFocus = False
        TellAlways 5
    Case 10                                        ' WM_ENABLE
        Win32.InvalidateRect mWnd, 0, 1
    Case 11                                        ' WM_SETREDRAW
        mQuiet = (W = 0)
        If W <> 0 And mStale Then mStale = False: Bars: Win32.InvalidateRect mWnd, 0, 1
    Case 48                                        ' WM_SETFONT
        mFont = W
        n = mHigh
        Measure
        If mHigh <> n Then
            Fit
            If Not mDrops Then Refresh             ' (one that drops is set right when it opens)
        End If
        If L <> 0 Then Win32.InvalidateRect mWnd, 0, 1
    Case 125                                       ' WM_STYLECHANGED: it may turn to the other side
        If W = -20 Then Bars: DrawAgain
    Case 49: Message = mFont                       ' WM_GETFONT
    Case 135                                       ' WM_GETDLGCODE
        Message = 129                              ' the arrows and letters
    Case 256: Message = KeyDown(W)
    Case 258: Typed W
    Case 276: ScrollAcross W And 65535, W \ 65536
    Case 277: ScrollDown W And 65535, W \ 65536
    Case 522                                       ' WM_MOUSEWHEEL
        Message = Wheel(W)
    Case 513, 515: If Win32.IsWindowEnabled(mWnd) <> 0 Then Pressed SignedWord(L), SignedWord(L \ 65536), Msg = 515, W
    Case 512: If mHeld Then Moved SignedWord(L), SignedWord(L \ 65536)
    Case 514: If mHeld Then Released Not mCombo Or OnItem(SignedWord(L), SignedWord(L \ 65536))
    Case 275                                       ' WM_TIMER
        If mHeld And W = 65534 Then Moved mMouseX, mMouseY
        If W = 65532 Then ForgetTyped
    Case 31: If mHeld Then LetGo: Tell 3           ' WM_CANCELMODE
    Case 130                                       ' WM_NCDESTROY
        ForgetAll
        MemFree mTabs
        Message = Win32.DefWindowProcW(mWnd, Msg, W, L)
    Case Else
        Message = Win32.DefWindowProcW(mWnd, Msg, W, L)
    End Select
End Function

Private Function SignedWord(ByVal N As LongLong) As Long
    SignedWord = N And 65535
    If SignedWord > 32767 Then SignedWord = SignedWord - 65536
End Function

Private Function ListMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim r(0 To 3) As Long, n As Long, wide As Long, high As Long
    n = mItems.Count
    ListMessage = LB_ERR
    Select Case Msg
    Case &H180: ListMessage = AddItem(-1, L, (mStyle And 2) <> 0)
    Case &H181
        If W >= -1 And W <= n Then ListMessage = AddItem(W, L, False)
    Case &H182: If W >= 0 And W < n Then ListMessage = RemoveItem(W)
    Case &H184: ForgetAll: Changed: ListMessage = 0
    Case &H183: ListMessage = ChooseRange(W, L)
    Case &H185: ListMessage = Choose1(L, W <> 0)
    Case &H186: ListMessage = MakeCurrent(W)
    Case &H187: If W >= 0 And W < n Then ListMessage = -CLng(IsChosen(W))
    Case &H188: If mMulti = 0 Then ListMessage = mSel Else ListMessage = mCaret
    Case &H189: If W >= 0 And W < n Then ListMessage = GiveText(W, L)
    Case &H18A
        If W >= 0 And W < n Then
            If mTexts Then ListMessage = StrLenB(MemLongLong(mItems.Item(W))) \ 2 Else ListMessage = 8
        End If
    Case &H18B: ListMessage = n
    Case &H18E: ListMessage = mTop
    Case &H18F: ListMessage = Find(W, L, False)
    Case &H1A2: ListMessage = Find(W, L, True)
    Case &H18C
        n = Find(W, L, False)
        If n >= 0 Then ListMessage = MakeCurrent(n)
    Case &H190: If mMulti > 0 Then ListMessage = ChosenItems(0, 0)
    Case &H191: If mMulti > 0 Then ListMessage = ChosenItems(W, L)
    Case &H192: If (mStyle And &H80) <> 0 Then SetTabs W, L: ListMessage = 1 Else ListMessage = 0
    Case &H193: ListMessage = mExtent
    Case &H194: mExtent = W: mWasWide = True
        If mQuiet Then
            mStale = True
        Else
            Bars
            ClientSize wide, high
            If (mStyle And &H100000) <> 0 Or mExtent <= wide Then Across LeftOff()
            ClampTop
        End If
        ListMessage = 0
    Case &H195: ListMessage = 0: If mColumns And W > 0 Then mWide = W: Settle
    Case &H197: If W = 0 Or (W > 0 And W < n) Then GoTop W: ListMessage = 0
    Case &H198
        If W >= -1 And (W < n Or W = 0) Then ItemPlace W, r: r(0) = r(0) + LeftOff(): r(2) = r(2) + LeftOff(): ListMessage = -CLng(IsSeen(W))
        MemCopy L, VarPtr(r(0)), 16
    Case &H199: If W >= 0 And W < n Then ListMessage = MemLongLong(mItems.Item(W) + 8)
    Case &H19A
        If W = -1 Then
            For n = 0 To n - 1: MemLongLong(mItems.Item(n) + 8) = L: Next
            ListMessage = 1
        ElseIf W >= 0 And W < n Then
            MemLongLong(mItems.Item(W) + 8) = L: ListMessage = 1
        End If
    Case &H19B
        If mMulti > 0 Then ListMessage = 0: ChooseFrom L And 65535, (L \ 65536) And 65535, W <> 0
    Case &H19C
        If W >= -1 And W < n Then
            mAnchor = W
            If mMulti = 2 Then mSel = W
            Show W, True
            ListMessage = 0
        End If
    Case &H19D: ListMessage = mAnchor
    Case &H19E: If mSel < 0 Or (mMulti > 0 And W < n) Then CaretTo W: ListMessage = 0
    Case &H19F: ListMessage = mCaret
    Case &H1A0
        If L > 0 And L < 256 Then
            If mDraws < 2 Then
                mHigh = L: ListMessage = 0
            ElseIf W >= 0 And W < n Then
                MemLong(mItems.Item(W) + 20) = L: ListMessage = 0
            End If
            If mDrops Then MainBar Else GoTop mTop
            DrawAgain
        End If
    Case &H1A1
        If mDraws < 2 Or n = 0 Then
            ListMessage = mHigh
        ElseIf W >= 0 And W < n Then
            ListMessage = HighOf(W)
        End If
    Case &H1A3, &H1A4                              ' (the closed combo box has the focus, or no longer)
        CaretAgain
        mHasFocus = Msg = &H1A3
        CaretAgain
        ListMessage = 0
    Case &H1A5: ListMessage = mLocale: mLocale = W
    Case &H1A6: ListMessage = mLocale
    Case &H1A8: ListMessage = 0                    ' LB_INITSTORAGE
    Case &H1A9: ListMessage = Hit(SignedWord(L), SignedWord(L \ 65536), n) And 65535: ListMessage = ListMessage Or CLngLng(n) * 65536
    Case &H1B2: ListMessage = Rows(): If n > 0 And n < Rows() Then ListMessage = n        ' LB_GETLISTBOXINFO
    End Select
End Function

' ---------------------------------------------------------------- the items

Private Function TextOf(ByVal Address As LongLong) As LongLong
    Dim n As LongLong
    If Address = 0 Then Exit Function
    Do While MemInteger(Address + n) <> 0: n = n + 2: Loop
    TextOf = StrAlloc(n)
    MemCopy TextOf, Address, n
End Function

Private Function AddItem(ByVal At As Long, ByVal L As LongLong, ByVal InOrder As Boolean) As Long
    Dim p As LongLong, s As LongLong, n As Long
    n = mItems.Count
    If mTexts Then s = TextOf(L)
    If InOrder Then At = PlaceFor(s, L) Else If At < 0 Then At = n
    p = mItems.Insert(At)
    If p = 0 Then StrFree s: Tell -2: AddItem = LB_ERRSPACE: Exit Function
    MemLongLong(p) = s
    If Not mTexts Then MemLongLong(p + 8) = L
    If mDraws = 2 Then MemLong(p + 20) = AskHeight(At, L)
    If n = 0 Then mCaret = 0 Else If mMulti = 0 And mSel >= At Then mSel = mSel + 1
    AddItem = At
    Changed
End Function

' Where a new one goes in order. (Next to one that is the same: where the search meets that.)
Private Function PlaceFor(ByVal S As LongLong, ByVal Data As LongLong) As Long
    Dim lo As Long, hi As Long, k As Long, c As Long
    hi = mItems.Count - 1
    Do While lo <= hi
        k = (lo + hi) \ 2
        If mTexts Then c = Ordered(MemLongLong(mItems.Item(k)), S) Else c = Compared(k, Data, False)
        If c = 0 Then PlaceFor = k: Exit Function
        If c > 0 Then hi = k - 1 Else lo = k + 1
    Loop
    PlaceFor = lo
End Function

' WM_COMPAREITEM: the order of an item and a new one, whose texts only the parent knows.
Private Function Compared(ByVal At As Long, ByVal Data As LongLong, ByVal NewFirst As Boolean) As Long
    Dim c(0 To 6) As LongLong
    MemLong(VarPtr(c(0))) = IIf(mCombo, 3, 2)
    MemLong(VarPtr(c(0)) + 4) = IdOf()
    c(1) = mWnd
    c(2) = At: c(3) = MemLongLong(mItems.Item(At) + 8)
    c(4) = &HFFFFFFFF^: c(5) = Data
    If NewFirst Then c(4) = c(2): c(5) = c(3): c(2) = &HFFFFFFFF^: c(3) = Data
    MemLong(VarPtr(c(6))) = mLocale
    Compared = Win32.SendMessageW(mHost, 57, IdOf(), VarPtr(c(0)))
End Function

' The user's order of texts, but a text that begins with [ comes after the letters and digits.
Private Function Ordered(ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim x As Boolean, y As Boolean
    x = MemInteger(A) = 91: y = MemInteger(B) = 91
    If x <> y Then
        If x Then If BeginsWord(B) Then Ordered = 1: Exit Function
        If y Then If BeginsWord(A) Then Ordered = -1: Exit Function
    End If
    Ordered = TextCompare(A, B)
End Function

Private Function BeginsWord(ByVal S As LongLong) As Boolean
    Dim c As String
    If StrLenB(S) = 0 Then Exit Function
    c = ChrW$(MemInteger(S))
    BeginsWord = TextCompare(StrPtr(c), StrPtr("0")) >= 0
End Function

Private Function RemoveItem(ByVal At As Long) As Long
    If mItems.Count = 1 Then ForgetAll: Changed: Exit Function
    Gone At
    mItems.Remove At
    If mMulti = 0 Then If mSel = At Then mSel = -1 Else If mSel > At Then mSel = mSel - 1
    If mAnchor >= At Then mAnchor = -1
    If mCaret > 0 And (mCaret = At Or mCaret >= mItems.Count) Then mCaret = mCaret - 1
    If (mStyle And &H300000) = &H100000 Or (mDraws = 2 And Not mCombo) Then GoTop mTop
    RemoveItem = mItems.Count
    Show mCaret, True
    Changed
End Function

' WM_DELETEITEM. (Windows also sends it for a text, but not for one that goes with all others.)
Private Sub Gone(ByVal At As Long)
    Dim d(0 To 3) As LongLong
    d(3) = MemLongLong(mItems.Item(At) + 8)
    MemLong(VarPtr(d(0))) = IIf(mCombo, 3, 2)
    MemLong(VarPtr(d(0)) + 4) = IdOf()
    MemLong(VarPtr(d(1))) = At
    d(2) = mWnd
    Win32.SendMessageW mHost, 45, IdOf(), VarPtr(d(0))
End Sub

Private Sub ForgetAll()
    Dim i As Long
    If mItems.Count = 0 Then Exit Sub
    If mDraws > 0 Then For i = mItems.Count - 1 To 0 Step -1: Gone i: Next
    mItems.Clear
    mSel = -1: mCaret = 0: mTop = 0: mX = 0
End Sub

Private Function GiveText(ByVal At As Long, ByVal L As LongLong) As Long
    Dim p As LongLong, n As LongLong
    p = mItems.Item(At)
    If Not mTexts Then MemLongLong(L) = MemLongLong(p + 8): GiveText = 8: Exit Function
    p = MemLongLong(p)
    n = StrLenB(p)
    If n > 0 Then MemCopy L, p, n
    MemInteger(L + n) = 0
    GiveText = n \ 2
End Function

' The next item after From, round the end, that begins with a text or is that text.
Private Function Find(ByVal From As LongLong, ByVal L As LongLong, ByVal Whole As Boolean) As Long
    Dim s As LongLong, i As Long, k As Long, n As Long
    Find = LB_ERR
    n = mItems.Count
    If n = 0 Then Exit Function
    If mTexts Then s = TextOf(L)
    If From < -1 Or From >= n Then From = -1
    i = From
    For k = 1 To n
        i = i + 1: If i >= n Then i = 0
        If mTexts Then
            If Matches(MemLongLong(mItems.Item(i)), s, Whole) Then Find = i: Exit For
        ElseIf (mStyle And 2) <> 0 Then
            If Compared(i, L, True) = 0 Then Find = i: Exit For
        ElseIf MemLongLong(mItems.Item(i) + 8) = L Then
            Find = i: Exit For
        End If
    Next
    StrFree s
End Function

' Begins: without the [ or [- that Item begins with, when S has none.
Private Function Matches(ByVal Item As LongLong, ByVal S As LongLong, ByVal Whole As Boolean) As Boolean
    Dim part As LongLong, n As LongLong, k As LongLong
    n = StrLenB(S)
    If n = 0 Then Exit Function
    If Whole Then Matches = TextCompare(Item, S) = 0: Exit Function
    If MemInteger(Item) = 91 And MemInteger(S) <> 91 Then k = 2: If MemInteger(Item + 2) = 45 Then k = 4
    If StrLenB(Item) - k < n Then Exit Function
    part = StrAlloc(n)
    MemCopy part, Item + k, n
    Matches = TextCompare(part, S) = 0
    StrFree part
End Function

' ---------------------------------------------------------------- what is chosen

Private Function IsChosen(ByVal At As Long) As Boolean
    If mMulti = 0 Then IsChosen = At = mSel Else IsChosen = MemLong(mItems.Item(At) + 16) <> 0
End Function

Private Sub Mark(ByVal At As Long, ByVal Yes As Boolean)
    If IsChosen(At) = Yes Then Exit Sub
    If mMulti = 0 Then mSel = IIf(Yes, At, -1) Else MemLong(mItems.Item(At) + 16) = -CLng(Yes)
    Again At
End Sub

' It is to be drawn as a chosen one: while the mouse is held, extended, those from the anchor to the caret show what they will be.
Private Function Lit(ByVal At As Long) As Boolean
    If mHeld And mMulti = 2 And At <> mAnchor Then
        If Between(At, mAnchor, mCaret) Then Lit = mFill: Exit Function
        If Not mKeeps Then Exit Function
    End If
    Lit = IsChosen(At)
End Function

Private Function MakeCurrent(ByVal At As LongLong) As Long
    Dim was As Long
    MakeCurrent = LB_ERR
    If mMulti > 0 Or At < -1 Or At >= mItems.Count Then Exit Function
    was = mSel
    If was >= 0 Then Mark was, False
    If mItems.Count = 0 Then mCaret = 0: CaretAgain
    If At >= 0 Then
        Mark At, True
        MoveCaret At
        Show At, True
        If Not mQuiet And Not mDrops Then ClampTop
    End If
    MakeCurrent = At
End Function

' The combo box closes: the item that was chosen before. The caret stays.
Friend Sub ChooseAgain(ByVal At As Long)
    If mCaret < mTop Or Not IsSeen(mCaret - 1) Then Show mCaret, True
    If mSel >= 0 Then Mark mSel, False
    If At >= 0 Then Mark At, True
End Sub

' (it has the focus now)
Friend Sub CaretToChosen()
    MoveCaret mSel
End Sub

Private Function Choose1(ByVal At As LongLong, ByVal Yes As Boolean) As Long
    Dim i As Long
    Choose1 = LB_ERR
    If mMulti = 0 Or At < -1 Or At >= mItems.Count Then Exit Function
    If At = -1 Then
        For i = 0 To mItems.Count - 1: Mark i, Yes: Next
    Else
        Mark At, Yes
        If Yes Then MoveCaret At: mSel = At: mAnchor = At: Show At, False
    End If
    Choose1 = 0
End Function

Private Sub ChooseFrom(ByVal A As Long, ByVal B As Long, ByVal Yes As Boolean)
    Dim i As Long
    If A > B Then i = A: A = B: B = i
    If A < 0 Then A = 0
    If B >= mItems.Count Then B = mItems.Count - 1
    For i = A To B: Mark i, Yes: Next
End Sub

Private Function ChooseRange(ByVal A As LongLong, ByVal B As LongLong) As Long
    ChooseRange = LB_ERR
    If mMulti = 0 Then Exit Function
    ' (from the greater to the smaller: they are no longer chosen. What is below 0 counts as very large for that.)
    ChooseFrom A, B, A <> B And (A < B) = ((A < 0) = (B < 0))
    ChooseRange = 0
End Function

Private Function Between(ByVal At As Long, ByVal A As Long, ByVal B As Long) As Boolean
    Between = (At >= A) = (At <= B) Or At = A Or At = B
End Function

Private Function SmallerOf(ByVal A As Long, ByVal B As Long) As Long
    SmallerOf = IIf(A < B, A, B)
End Function

Private Function LargerOf(ByVal A As Long, ByVal B As Long) As Long
    LargerOf = IIf(A > B, A, B)
End Function

' How many are chosen; the numbers of the first Room of them go to an address.
Private Function ChosenItems(ByVal Room As LongLong, ByVal Address As LongLong) As Long
    Dim i As Long, n As Long
    For i = 0 To mItems.Count - 1
        If MemLong(mItems.Item(i) + 16) <> 0 Then
            If n < Room Then MemLong(Address + n * 4) = i
            If Address <> 0 And n >= Room Then Exit For
            n = n + 1
        End If
    Next
    ChosenItems = n
End Function

Private Sub MoveCaret(ByVal At As Long)
    If At = mCaret Then Exit Sub
    CaretAgain
    mCaret = At
    CaretAgain
    If mHeld And mMulti = 2 Then DrawAgain
End Sub

Private Sub CaretTo(ByVal At As Long)
    MoveCaret At
    Show At, True
End Sub

' ---------------------------------------------------------------- places

Private Sub ClientSize(ByRef Wide As Long, ByRef High As Long)
    Dim r(0 To 3) As Long
    Win32.GetClientRect mWnd, VarPtr(r(0))
    Wide = r(2): High = r(3)
End Sub

' The texts are at the right, and so is the first column (WS_EX_RIGHT).
Private Function FromRight() As Boolean
    FromRight = (Win32.GetWindowLongPtrW(mWnd, -20) And &H1000) <> 0
End Function

' What is seen begins so far right of the left end of the items.
Private Function LeftOff() As Long
    Dim w As Long, h As Long
    LeftOff = mX
    If mColumns Then Exit Function
    If Not FromRight() Then Exit Function
    ClientSize w, h
    LeftOff = 0
    If (mStyle And &H100000) <> 0 And mItems.Count > 0 Then LeftOff = LargerOf(mExtent - w - mX, 0)
End Function

' How many items fit wholly under each other, at least 1; and how many columns.
Private Function Rows() As Long
    Dim w As Long, h As Long
    ClientSize w, h
    If mDraws = 2 Then Rows = Fitting(mTop, 1, h) Else Rows = h \ mHigh
    If Rows < 1 Then Rows = 1
End Function

' How high an item is.
Private Function HighOf(ByVal At As Long) As Long
    If mDraws < 2 Then HighOf = mHigh Else If At >= 0 And At < mItems.Count Then HighOf = MemLong(mItems.Item(At) + 20)
End Function

' Items with heights of their own: how many from At on, or back from At with By -1, fit in a height.
Private Function Fitting(ByVal At As Long, ByVal By As Long, ByVal High As Long) As Long
    Do While At >= 0 And At < mItems.Count
        High = High - HighOf(At)
        If High < 0 Then Exit Do
        Fitting = Fitting + 1: At = At + By
    Loop
End Function

Private Function ColumnsShown() As Long
    Dim w As Long, h As Long
    ClientSize w, h
    ColumnsShown = w \ mWide
    If ColumnsShown < 1 Then ColumnsShown = 1
End Function

Private Function PageItems() As Long
    PageItems = Rows()
    If mColumns Then PageItems = PageItems * ColumnsShown()
End Function

Private Function PageFrom(ByVal At As Long, ByVal By As Long) As Long
    Dim w As Long, h As Long
    ClientSize w, h
    If mDraws = 2 Then PageFrom = Fitting(At, By, h) Else PageFrom = PageItems()
End Function

Private Sub ItemPlace(ByVal At As Long, R() As Long)
    Dim w As Long, h As Long, k As Long
    ClientSize w, h
    If mColumns Then
        k = Rows()
        R(0) = (At \ k - mTop \ k) * mWide
        If FromRight() Then R(0) = w - mWide - R(0)
        R(2) = R(0) + mWide
        R(1) = (At Mod k) * mHigh
    Else
        R(0) = -LeftOff(): R(2) = w
        If (mStyle And &H100000) <> 0 Then If FromRight() Then R(2) = R(0) + LargerOf(mExtent, w)
        If mDraws < 2 Then
            R(1) = (At - mTop) * mHigh
        Else
            R(1) = 0
            For k = mTop To At - 1: R(1) = R(1) + HighOf(k): Next
            For k = At To mTop - 1: R(1) = R(1) - HighOf(k): Next
        End If
    End If
    R(3) = R(1) + HighOf(At)
End Sub

' Any of an item is in the window.
Private Function IsSeen(ByVal At As Long) As Boolean
    Dim w As Long, h As Long
    ClientSize w, h
    If mColumns Then
        IsSeen = At >= mTop And At < mTop + (ColumnsShown() + 1) * Rows()
    ElseIf mDraws = 2 Then
        IsSeen = At >= mTop And At <= mTop + Fitting(mTop, 1, h - 1)
    Else
        IsSeen = At >= mTop And At < mTop + (h + mHigh - 1) \ mHigh
    End If
End Function

' The item at a place; Outside 1: the place is not on one.
Private Function Hit(ByVal X As Long, ByVal Y As Long, ByRef Outside As Long) As Long
    Dim w As Long, h As Long, i As Long
    Outside = 0
    If Y < 0 Then Outside = 1: Hit = mTop: Exit Function
    ClientSize w, h
    If X < 0 Or Y < 0 Or X > w Or Y > h Then Outside = 1
    If Y < 0 Then Y = 0
    If Not mColumns And Y > h Then Y = h
    If mDraws = 2 Then i = Fitting(mTop, 1, Y) Else i = Y \ mHigh
    If mColumns Then
        If i >= Rows() Then i = Rows() - 1: Outside = 1
        If FromRight() Then X = LargerOf(w - X, 0)
        i = i + (X \ mWide) * Rows()
    End If
    i = i + mTop
    If i >= mItems.Count Then i = mItems.Count - 1: If mDraws < 2 Then Outside = 1
    Hit = i
End Function

' Tab stops, given in quarters of a letter's width.
Private Sub SetTabs(ByVal N As Long, ByVal Address As LongLong)
    Dim i As Long
    MemFree mTabs
    mTabs = 0: mTabCount = N
    If N > 0 Then mTabs = MemAlloc(N * 4)
    For i = 0 To N - 1
        MemLong(mTabs + i * 4) = MemLong(Address + i * 4) * mLetter \ 4
    Next
    DrawAgain
End Sub

Private Sub Sized()
    If Fit() Then Exit Sub
    GoTop mTop
    If mQuiet And Not mColumns And mItems.Count > 0 Then BarDown Else Bars
    Across LeftOff()
    CaretAgain
    If mColumns Then DrawAgain
End Sub

Private Sub Settle()
    GoTop mTop
    Bars
    DrawAgain
End Sub

' Makes the height that of whole items. True: it was another one.
Private Function Fit() As Boolean
    Dim r(0 To 3) As Long, w As Long, h As Long, k As Long
    If mHigh = 0 Then Exit Function
    ClientSize w, h
    ' (a scroll bar at the bottom does not count)
    k = h
    If (Win32.GetWindowLongPtrW(mWnd, -16) And &H100000) <> 0 Then k = h + Win32.GetSystemMetrics(3)
    If (mStyle And 256) = 0 And k Mod mHigh <> 0 Then
        Win32.GetWindowRect mWnd, VarPtr(r(0))
        Win32.SetWindowPos mWnd, 0, 0, 0, r(2) - r(0), r(3) - r(1) - k Mod mHigh, 22
        Fit = True
    End If
End Function

' ---------------------------------------------------------------- scrolling

Private Sub Bars()
    If Not mColumns Then BarDown
    BarAcross
End Sub

Private Sub Refresh()
    If mQuiet And mItems.Count > 0 Then Exit Sub
    GoTop mTop
    Bars
End Sub

' The bar that the items move by.
Private Sub MainBar()
    If mColumns Then BarAcross Else BarDown
End Sub

Private Sub BarDown()
    Dim w As Long, h As Long
    If (mStyle And &H200000) = 0 Then Exit Sub
    ClientSize w, h
    If mDraws = 2 Then h = Fitting(mItems.Count - 1, -1, h) Else h = h \ mHigh
    h = LargerOf(h, 1)
    TellBar 1, LargerOf(mItems.Count - 1, 0), h, mTop
End Sub

Private Sub BarAcross()
    Dim w As Long, h As Long, at As Long
    If (mStyle And &H100000) = 0 Then Exit Sub
    ClientSize w, h
    If mColumns Then
        at = mTop \ Rows()
        If FromRight() Then at = LargerOf(ColumnsOff() - at, 0)
        TellBar 0, LargerOf(mItems.Count - 1, 0) \ Rows(), ColumnsShown(), at
    ElseIf mExtent > 0 Or mWasWide Or (mStyle And &H201000) <> &H200000 Then
        TellBar 0, LargerOf(mExtent - 1, 0), w, LeftOff()
    End If
End Sub

' How many columns are not in the window.
Private Function ColumnsOff() As Long
    ColumnsOff = LargerOf(LargerOf(mItems.Count - 1, 0) \ Rows() + 1 - ColumnsShown(), 0)
End Function

Private Sub TellBar(ByVal Which As Long, ByVal Last As Long, ByVal Page As Long, ByVal Place As Long)
    Dim s(0 To 6) As Long                          ' SCROLLINFO
    s(0) = 28: s(1) = 7 Or IIf((mStyle And &H1000) <> 0, 8, 0)
    s(3) = Last: s(4) = Page: s(5) = Place
    Win32.SetScrollInfo mWnd, Which, VarPtr(s(0)), -CLng(Not mQuiet)
End Sub

Private Sub GoTop(ByVal At As Long)
    Dim k As Long, w As Long, h As Long
    If mColumns Then
        k = Rows()
        At = At - At Mod k
        If At > 0 And (mItems.Count - 1) \ k - At \ k + 1 < ColumnsShown() Then At = ((mItems.Count - 1) \ k - ColumnsShown() + 1) * k
    Else
        If mDraws = 2 Then
            ClientSize w, h
            k = LargerOf(Fitting(mItems.Count - 1, -1, h), 1)
        Else
            k = Rows()
        End If
        If At > mItems.Count - k Then At = mItems.Count - k
    End If
    If At < 0 Then At = 0
    If At = mTop Then
        MainBar
        Exit Sub
    End If
    mTop = At
    MainBar
    DrawAgain
End Sub

' Where there is a bar at the side, no room stays empty after the last item. (Without one Windows leaves that as it is.)
Private Sub ClampTop()
    If (mStyle And &H200000) <> 0 Then GoTop mTop
End Sub

' Scrolls until an item is seen.
Private Sub Show(ByVal At As Long, ByVal Wholly As Boolean)
    Dim w As Long, h As Long, k As Long
    If At < mTop Then GoTop At: Exit Sub
    ClientSize w, h
    ' (else one of which a part is seen will do)
    If Not Wholly And mDraws < 2 Then h = h + HighOf(At) - 1
    If mColumns Then
        k = ColumnsShown() * Rows()
        If At >= mTop + k + IIf(Wholly, 0, Rows()) Then GoTop At - k + Rows()
    ElseIf mDraws = 2 Then
        If At >= mTop + LargerOf(Fitting(mTop, 1, h), 1) Then GoTop At - LargerOf(Fitting(At, -1, h), 1) + 1
    Else
        k = LargerOf(h \ mHigh, 1)
        If At >= mTop + k Then GoTop At - k + 1
    End If
End Sub

Private Sub ScrollDown(ByVal Code As Long, ByVal Place As Long)
    If mColumns Then Exit Sub
    Select Case Code
    Case 0: GoTop mTop - 1
    Case 1: GoTop mTop + 1
    Case 2: GoTop mTop - LargerOf(PageFrom(mTop, -1) - 1, 1)
    Case 3: GoTop mTop + LargerOf(Rows() - 1, 1)
    Case 4, 5: GoTop BarPlace(1, Place)
    Case 6: GoTop 0
    Case 7: GoTop mItems.Count
    Case Else: Refresh
    End Select
End Sub

' Where the user holds the bar: all its bits, when it is really held.
Private Function BarPlace(ByVal Which As Long, ByVal Place As Long) As Long
    Dim s(0 To 6) As Long
    BarPlace = Place
    s(0) = 28: s(1) = 16                           ' SIF_TRACKPOS
    If Win32.GetScrollInfo(mWnd, Which, VarPtr(s(0))) <> 0 Then If (s(6) And 65535) = Place Then BarPlace = s(6)
End Function

Private Sub ScrollAcross(ByVal Code As Long, ByVal Place As Long)
    Dim w As Long, h As Long, x As Long, k As Long
    If mColumns Then
        k = Rows()
        If FromRight() Then
            If Code = 4 Or Code = 5 Then GoTop (ColumnsOff() - BarPlace(0, Place)) * k: Exit Sub
            If Code < 8 Then Code = Code Xor 1
        End If
        Select Case Code
        Case 0: GoTop mTop - k
        Case 1: GoTop mTop + k
        Case 2: GoTop mTop - PageItems()
        Case 3: GoTop mTop + PageItems()
        Case 4, 5: GoTop BarPlace(0, Place) * k
        Case 6: GoTop 0
        Case 7: GoTop mItems.Count - 1
        End Select
        Exit Sub
    End If
    ClientSize w, h
    x = LeftOff()
    Select Case Code
    Case 0: x = x - mLetter
    Case 1: x = x + mLetter
    Case 2: x = x - (w \ 3) * 2
    Case 3: x = x + (w \ 3) * 2
    Case 4, 5: x = BarPlace(0, Place)
    Case 6: x = 0
    Case 7: x = mExtent
    End Select
    BarAcross
    If Code = 8 And Not mQuiet Then Refresh
    Across x
End Sub

' X: how far what is seen begins right of the left end.
Private Sub Across(ByVal X As Long)
    Dim w As Long, h As Long
    ClientSize w, h
    If mItems.Count = 0 Then Exit Sub
    If FromRight() Then X = LargerOf(mExtent - w, 0) - X
    If X > mExtent - w Then X = mExtent - w
    If X < 0 Then X = 0
    If X = mX Then Exit Sub
    mX = X
    BarAcross
    DrawAgain
End Sub

' The mouse wheel turned N more: the whole steps in it, the rest waits. (A combo box that is closed counts here too.)
Friend Function Turns(ByVal N As Long, ByVal OneStep As Long) As Long
    If (N < 0) = (mTurned < 0) Then N = N + mTurned
    Turns = N \ OneStep
    mTurned = N Mod OneStep
End Function

Friend Sub ForgetTurns()
    mTurned = 0
End Sub

Private Function Wheel(ByVal W As LongLong) As LongLong
    Dim lines As Long, style As Long
    Wheel = 1
    style = Win32.GetWindowLongPtrW(mWnd, -16) And &H300000
    lines = Turns(SignedWord(W \ 65536), 40)       ' (three for a notch)
    If lines = 0 Or (lines > 0 And mTop = 0 And mX = 0) Then Exit Function
    If (style And &H200000) <> 0 Then
        GoTop mTop - lines
    ElseIf mColumns Then
        If (style And &H100000) <> 0 Then GoTop mTop - lines * Rows()
    ElseIf (style And &H100000) <> 0 Then
        Across LeftOff() - lines * mLetter
    End If
End Function

' ---------------------------------------------------------------- drawing

' The items changed: all of it is to be drawn again.
Private Sub Changed()
    If mQuiet Then mStale = True: Exit Sub
    Bars
    Win32.InvalidateRect mWnd, 0, 1
End Sub

Private Sub DrawAgain()
    If mQuiet Then mStale = True Else Win32.InvalidateRect mWnd, 0, 1
End Sub

Private Sub Again(ByVal At As Long)
    Dim r(0 To 3) As Long
    If mQuiet Then mStale = True: Exit Sub
    If Not IsSeen(At) Then Exit Sub
    ItemPlace At, r
    If mColumns And (mMulti > 0 Or (mStyle And &H80) <> 0) Then      ' (its text goes on in the next columns)
        If FromRight() Then r(0) = -&H7FFF& Else r(2) = &H7FFF&
    End If
    Win32.InvalidateRect mWnd, VarPtr(r(0)), 1
End Sub

Private Sub CaretAgain()
    If mHasFocus And mCaret >= 0 And mCaret < mItems.Count Then Again mCaret
    If mHasFocus And mItems.Count = 0 Then DrawAgain
End Sub

Private Function Ground(ByVal Dc As LongLong) As LongLong
    Ground = Win32.SendMessageW(mHost, 308, Dc, mWnd)          ' WM_CTLCOLORLISTBOX
End Function

Private Sub Erase1(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long
    Win32.GetClientRect mWnd, VarPtr(r(0))
    Win32.FillRect Dc, VarPtr(r(0)), Ground(Dc)
End Sub

Private Sub PaintAll(ByVal Given As LongLong)
    Dim ps(0 To 8) As LongLong, dc As LongLong, old As LongLong, i As Long, brush As LongLong, r(0 To 3) As Long, w As Long, h As Long
    dc = Given
    If dc = 0 Then dc = Win32.BeginPaint(mWnd, VarPtr(ps(0)))
    If Not mQuiet Then
        If mFont <> 0 Then old = Win32.SelectObject(dc, mFont)
        brush = Ground(dc)
        ClientSize w, h
        For i = mTop To mItems.Count - 1
            ItemPlace i, r
            If mColumns Then If r(0) >= w Or r(2) <= 0 Then Exit For
            If Not mColumns Then If r(1) >= h Then Exit For
            DrawOne dc, i, r, brush
        Next
        If mItems.Count = 0 And mHasFocus And mCaret = 0 Then
            ItemPlace 0, r
            If mDraws > 0 Then LetDraw dc, -1, r Else Dots dc, r
        End If
        If mFont <> 0 Then Win32.SelectObject dc, old
    End If
    If Given = 0 Then Win32.EndPaint mWnd, VarPtr(ps(0))
End Sub

Private Sub Dots(ByVal Dc As LongLong, R() As Long)
    Dim fore As Long, back As Long
    fore = Win32.SetTextColor(Dc, 0)
    back = Win32.SetBkColor(Dc, &HFFFFFF)
    Win32.DrawFocusRect Dc, VarPtr(R(0))
    Win32.SetBkColor Dc, back
    Win32.SetTextColor Dc, fore
End Sub

' WM_DRAWITEM: the parent draws it.
Private Sub LetDraw(ByVal Dc As LongLong, ByVal At As Long, R() As Long)
    Dim d(0 To 7) As LongLong, s As Long
    If At >= 0 Then d(7) = MemLongLong(mItems.Item(At) + 8): If Lit(At) Then s = 1
    If Win32.IsWindowEnabled(mWnd) = 0 Then s = s Or 4
    If mHasFocus And At = IIf(mItems.Count = 0, -1, mCaret) Then s = s Or 16
    MemLong(VarPtr(d(0))) = IIf(mCombo, 3, 2)
    MemLong(VarPtr(d(0)) + 4) = IdOf()
    MemLong(VarPtr(d(1))) = At
    MemLong(VarPtr(d(1)) + 4) = 1
    MemLong(VarPtr(d(2))) = s
    d(3) = mWnd: d(4) = Dc
    MemCopy VarPtr(d(5)), VarPtr(R(0)), 16
    Win32.SendMessageW mHost, 43, IdOf(), VarPtr(d(0))
End Sub

Private Sub DrawOne(ByVal Dc As LongLong, ByVal At As Long, R() As Long, ByVal Ground As LongLong)
    Dim s As LongLong, n As Long, back As Long, fore As Long, shown As Boolean, off As Boolean, columnTabs As Boolean
    Dim size As LongLong, brush As LongLong, saved As Long, x As Long, align As Long, origin As Long
    If mDraws > 0 Then LetDraw Dc, At, R: Exit Sub
    s = MemLongLong(mItems.Item(At))
    shown = Lit(At)
    columnTabs = mColumns And (mStyle And &H80) <> 0
    off = Win32.IsWindowEnabled(mWnd) = 0
    back = Win32.SetBkColor(Dc, Win32.GetSysColor(13))
    If Not shown Then Win32.SetBkColor Dc, back
    If off Then
        fore = Win32.SetTextColor(Dc, Win32.GetSysColor(17))
    ElseIf shown Then
        fore = Win32.SetTextColor(Dc, Win32.GetSysColor(14))
    End If
    If shown Then
        Win32.FillRect Dc, VarPtr(R(0)), Win32.GetSysColorBrush(13)
    ElseIf columnTabs Or (mMulti > 0 And (mStyle And &H80) = 0) Then
        ' (the ground of the texts, not the brush; but the brush where columns have tab stops)
        If columnTabs Then brush = Ground Else brush = Win32.CreateSolidBrush(back)
        Win32.FillRect Dc, VarPtr(R(0)), brush
        If Not columnTabs Then Win32.DeleteObject brush
    End If
    n = StrLenB(s) \ 2
    x = R(0) + IIf(mColumns, 0, 2)
    align = Win32.SetTextAlign(Dc, IIf((Win32.GetWindowLongPtrW(mWnd, -20) And &H2000) <> 0, 256, 0))       ' WS_EX_RTLREADING, TA_RTLREADING
    If FromRight() Then
        Win32.GetTextExtentPoint32W Dc, s, n, VarPtr(size)
        x = R(2) - MemLong(VarPtr(size)) - IIf(mColumns, 0, 2)
    End If
    origin = R(0)
    If (mStyle And &H80) <> 0 And Win32.GetTextAlign(Dc) = 256 Then      ' (then TabbedTextOut goes to the left from x on)
        If FromRight() Then origin = R(2): x = R(2) - IIf(mColumns, 0, 2)
    End If
    If n > 0 Then
        If mColumns And mMulti = 0 And (mStyle And &H80) = 0 Then saved = Win32.SaveDC(Dc): Win32.IntersectClipRect Dc, R(0), R(1), R(2), R(3)
        If (mStyle And &H80) <> 0 Then
            Win32.TabbedTextOutW Dc, x, R(1), s, n, mTabCount, mTabs, origin
        Else
            Win32.TextOutW Dc, x, R(1), s, n
        End If
        If mColumns And mMulti = 0 And (mStyle And &H80) = 0 Then Win32.RestoreDC Dc, saved
    End If
    Win32.SetTextAlign Dc, align
    If shown Then Win32.SetBkColor Dc, back
    If shown Or off Then Win32.SetTextColor Dc, fore
    If mHasFocus And At = mCaret Then Dots Dc, R
    ' (where the next letter goes in the text that was typed)
    If mLetters > 0 And mMulti = 0 And At = mSel And mLetters <= n And Not mColumns And (mStyle And &H80) = 0 Then
        Win32.GetTextExtentPoint32W Dc, s, mLetters, VarPtr(size)
        Win32.BitBlt Dc, x + (size And 65535) - 1, R(1) + 1, 1, mHigh - 2, 0, 0, 0, &H550009            ' DSTINVERT
    End If
End Sub

' ---------------------------------------------------------------- keys

Private Function KeyDown(ByVal Key As Long) As LongLong
    Dim at As Long, n As Long, shift As Boolean, answer As LongLong
    If mHeld Then Exit Function
    n = mItems.Count
    If n = 0 And Key <> 115 Then Exit Function     ' (F4 is asked for always)
    If (mStyle And &H400) <> 0 Then                ' LBS_WANTKEYBOARDINPUT
        answer = Win32.SendMessageW(mHost, 46, Key Or CLngLng(mCaret) * 65536, mWnd)          ' WM_VKEYTOITEM
        If answer = -2 Then Exit Function
        If answer >= 0 Then
            If mMulti = 0 And answer = mSel Then Tell 1 Else GoWith answer, Win32.GetKeyState(16) < 0
            Exit Function
        End If
    End If
    If n = 0 Then Exit Function
    shift = Win32.GetKeyState(16) < 0
    at = mCaret
    Select Case Key
    Case 32
        If mMulti = 1 Or (mAdds And Not shift) Then
            mFill = Not IsChosen(at)
            Mark at, mFill
            mSel = at: mAnchor = at
            Show at, True
            Tell 1
            Exit Function
        End If
    Case 33: at = at - LargerOf(PageFrom(at, -1) - 1, 1)
    Case 34
        If at < 0 And mDraws = 2 Then at = LargerOf(PageFrom(0, 1), 1) - 1 Else at = at + LargerOf(PageFrom(at, 1) - 1, 1)
    Case 35: at = n - 1
    Case 36: at = 0
    Case 37, 39                                    ' (they scroll where there is something to scroll)
        If Not mColumns And (Win32.GetWindowLongPtrW(mWnd, -16) And &H100000) <> 0 Then
            Win32.PostMessageW mWnd, 276, IIf(Key = 37, 0, 1), 0
            Exit Function
        End If
        If mColumns Then If FromRight() Then Key = 76 - Key
        If Not mColumns Then
            at = Stepped(Key - 38)
        ElseIf Key = 37 Then
            If at >= Rows() Then at = at - Rows()
        ElseIf at \ Rows() < n \ Rows() Then
            at = at + Rows()
        End If
    Case 38: at = Stepped(-1)
    Case 40: at = Stepped(1)
    Case 191, 220                                  ' Ctrl+/ all, Ctrl+\ only the caret's one
        If mMulti < 2 Or Win32.GetKeyState(17) >= 0 Then Exit Function
        For at = 0 To n - 1: Mark at, Key = 191 Or at = mCaret: Next
        TellAlways 1
        Exit Function
    Case 119                                       ' Shift+F8
        If shift And mMulti = 2 And Win32.GetKeyState(17) >= 0 Then mAdds = Not mAdds
        Exit Function
    Case Else: Exit Function
    End Select
    GoWith at, shift
End Function

' One further than the caret. Another one is chosen, or none: the caret's one; but no step over the chosen one next to it.
Private Function Stepped(ByVal By As Long) As Long
    If mMulti > 0 Then
        Stepped = mCaret + By
    ElseIf mSel < 0 Or Abs(mSel - mCaret) > 1 Then
        Stepped = mCaret
    ElseIf By < 0 Then
        Stepped = LargerOf(mSel, mCaret) + By
    Else
        Stepped = SmallerOf(mSel, mCaret) + By
    End If
End Function

' The caret goes to an item, and with it what is chosen.
Private Sub GoWith(ByVal At As Long, ByVal Shift As Boolean)
    If At >= mItems.Count Then At = mItems.Count - 1
    If At < 0 Then At = 0
    If mMulti = 0 Then
        If At = mSel Then Exit Sub
        ForgetTyped
        StepTo At
        If Not mQuiet Then ClampTop
        mAnchor = At
    Else
        If mMulti = 2 Then
            If Shift Then
                Extend At
            ElseIf Not mAdds Then
                Only At
            End If
        End If
        MoveCaret At
        Show At, True
        ClampTop
    End If
    Tell 1
End Sub

' A key or the mouse chooses an item. In a combo box the one before it stays in sight, also when there is no room for both.
Private Sub StepTo(ByVal At As Long)
    Dim top As Long
    top = mTop
    MakeCurrent At
    If mCombo And mDraws = 2 And At > top And mTop = At Then GoTop At - 1
End Sub

' Extended: this one is chosen and no other.
Private Sub Only(ByVal At As Long)
    Dim i As Long
    For i = 0 To mItems.Count - 1: Mark i, i = At: Next
    mSel = At: mAnchor = At: mFill = True
End Sub

' Extended: those from the anchor to this one become as the anchor is, those from there to where it ended before are no longer chosen
' (and no other is, but for F8).
Private Sub Extend(ByVal At As Long)
    Dim i As Long, yes As Boolean
    If mAnchor < 0 Then mAnchor = At: mSel = At
    yes = IsChosen(mAnchor)
    For i = 0 To mItems.Count - 1
        If Between(i, mAnchor, At) Then
            If Not Between(i, mAnchor, mSel) Then Mark i, yes
        ElseIf Not mAdds Or Between(i, mAnchor, mSel) Then
            Mark i, False
        End If
    Next
    mSel = At
End Sub

Friend Sub ForgetTyped()
    Win32.KillTimer mWnd, 65532
    If mLetters = 0 Then Exit Sub
    mLetters = 0
    If mMulti = 0 And mSel >= 0 Then Again mSel    ' (the line after the letters goes away)
End Sub

' A letter: to the next item that begins with it; in a sorted list to the first one that begins with all that was typed.
Private Sub Typed(ByVal Char As Long)
    Dim s As String, i As Long, answer As LongLong
    If mHeld Then Exit Sub
    If Not mTexts Then
        If mItems.Count = 0 Or (Char = 32 And ((mStyle And 8) <> 0 Or mAdds)) Then Exit Sub
        answer = Win32.SendMessageW(mHost, 47, Char Or CLngLng(mCaret) * 65536, mWnd)         ' WM_CHARTOITEM
        If answer >= 0 Then GoWith answer, Win32.GetKeyState(16) < 0
        Exit Sub
    End If
    If Char = 8 Then
        ' (Windows searches the text as it was once more, before it is a letter shorter)
        If mLetters = 0 Then Exit Sub
        mTyped = Strings.Left$(mTyped, mLetters): mLetters = mLetters - 1
        s = mTyped
    ElseIf Char = 27 Then
        ForgetTyped
        Exit Sub
    ElseIf Char < 32 Or (Char = 32 And (mLetters = 0 Or (mStyle And 8) <> 0 Or mAdds)) Then
        Exit Sub
    ElseIf (mStyle And 2) <> 0 Then
        Win32.SetTimer mWnd, 65532, 2000, 0        ' (letters after a rest begin a new word)
        s = Strings.Left$(mTyped, mLetters) & ChrW$(Char)
    Else
        s = ChrW$(Char)
    End If
    i = Find(IIf((mStyle And 2) <> 0, -1, mCaret), StrPtr(s), False)
    If i < 0 Then
        ' (the same letter again: the next one with it)
        If mLetters <> 1 Or mTyped <> ChrW$(Char) Or Char = 8 Then Exit Sub
        i = Find(mCaret, StrPtr(mTyped), False)
        If i < 0 Then Exit Sub
    ElseIf (mStyle And 2) <> 0 And Char <> 8 Then
        mTyped = s: mLetters = mLetters + 1
    End If
    If mMulti = 2 Then If Win32.GetKeyState(16) < 0 Then Extend i Else If Not mAdds Then Only i
    If mMulti = 0 Then MakeCurrent i: mAnchor = i Else MoveCaret i: Show i, True
    If mDrops Then ClampTop
    Tell 1
End Sub

' ---------------------------------------------------------------- the mouse

Private Sub Pressed(ByVal X As Long, ByVal Y As Long, ByVal Twice As Boolean, ByVal Keys As LongLong)
    Dim at As Long, out As Long, i As Long
    If mHeld Then LetGo
    mAdds = False
    at = Hit(X, Y, out)
    If mCombo Then
        FocusHost
        If at < 0 Or out <> 0 Then Exit Sub
    ElseIf Win32.GetFocus() <> mWnd Then
        Win32.SetFocus mWnd
    End If
    If at < 0 Or out <> 0 Then Exit Sub
    If mCombo Then Tell 101
    If Twice Then Tell 2: Show mCaret, True: Exit Sub
    mHeld = True: mMouseX = X: mMouseY = Y
    Win32.SetCapture mWnd
    Win32.SetTimer mWnd, 65534, 400, 0
    mKeeps = False
    mFill = True
    If mMulti = 0 Then
        If at <> mSel Then StepTo at Else MoveCaret at
        mAnchor = at
        Exit Sub
    ElseIf mMulti = 2 And (Keys And 4) <> 0 And (mAnchor >= 0 Or (Keys And 8) <> 0) Then
        If mAnchor < 0 Then
            If mSel >= 0 Then ChooseFrom 0, mSel, False
            mAnchor = at: mSel = at
        End If
        mKeeps = (Keys And 8) <> 0
        If mKeeps Then
            mFill = IsChosen(mAnchor)
            ChooseFrom mAnchor, mSel, False
            Mark mAnchor, mFill
        Else
            For i = 0 To mItems.Count - 1: If i <> mAnchor Then Mark i, False
            Next
        End If
        MoveCaret at
    ElseIf mMulti = 1 Or (Keys And 8) <> 0 Then
        mKeeps = True
        mFill = Not IsChosen(at)
        Mark at, mFill
        mSel = at: mAnchor = at
        MoveCaret at
    Else
        Only at
        MoveCaret at
    End If
    Show at, True
    ClampTop
    If mMulti = 2 Then DrawAgain
End Sub

Private Sub FocusHost()
    If Win32.GetFocus() <> mHost And Win32.GetAncestor(Win32.GetFocus(), 1) <> mHost Then Win32.SetFocus mHost
End Sub

Private Sub Moved(ByVal X As Long, ByVal Y As Long)
    Dim at As Long, out As Long, w As Long, h As Long
    mMouseX = X: mMouseY = Y
    ClientSize w, h
    If mColumns Then
        If X < 0 Then ScrollAcross 0, 0: Hurry 38 + X
        If X >= w - 1 Then ScrollAcross 1, 0: Hurry 37 + w - X
    Else
        If Y < 0 Then GoTop mTop - 1: Hurry 26 + Y
        If Y >= h - 1 Then GoTop mTop + 1: Hurry 25 + h - Y
    End If
    at = Hit(LargerOf(X, 0), Y, out)
    If at < 0 Then
        If mCombo Then mAnchor = -1
        Exit Sub
    End If
    If mMulti = 0 Then
        If at <> mSel Then StepTo at: mAnchor = at
        If mCombo Then If out <> 0 Then Mark at, False         ' (none is chosen while the mouse is on none)
    ElseIf at <> mCaret Then
        MoveCaret at
        Show at, True
    End If
End Sub

' The mouse is held outside: the farther away, the sooner comes the next line.
Private Sub Hurry(ByVal Time16 As Long)
    Win32.SetTimer mWnd, 65534, LargerOf(Time16 * 16, 10), 0
End Sub

Private Sub Released(ByVal Inside As Boolean)
    LetGo
    Tell IIf(Inside, 1, 100)
End Sub

Private Function IsInside(ByVal X As Long, ByVal Y As Long) As Boolean
    Dim w As Long, h As Long
    ClientSize w, h
    IsInside = X >= 0 And Y >= 0 And X < w And Y < h
End Function

Private Function OnItem(ByVal X As Long, ByVal Y As Long) As Boolean
    Dim out As Long
    If Hit(X, Y, out) >= 0 Then OnItem = out = 0
End Function

Private Sub LetGo()
    Dim i As Long
    If mMulti = 2 Then
        For i = 0 To mItems.Count - 1: Mark i, Lit(i): Next
        mSel = mCaret
    End If
    mHeld = False
    Win32.KillTimer mWnd, 65534
    Win32.ReleaseCapture
End Sub

Private Sub Hover(ByVal X As Long, ByVal Y As Long)
    Dim at As Long, out As Long
    at = Hit(X, Y, out)
    If out <> 0 Then Exit Sub
    If at <> mSel Then StepTo at
    mAnchor = at
End Sub

' The list of a combo box while it is open: the item under the mouse is the chosen one. It has the mouse until it closes.
Private Sub Dropped(ByVal Msg As Long, ByVal X As Long, ByVal Y As Long)
    Dim w As Long, h As Long, inside As Boolean, r(0 To 3) As Long, p(0 To 1) As Long
    ClientSize w, h
    inside = IsInside(X, Y)
    Select Case Msg
    Case 512
        If mHeld Then
            Moved X, Y
        ElseIf inside Then
            If mItems.Count = 0 Then mCaret = -1: mAnchor = -1: DrawAgain
            Hover X, Y
        End If
    Case 513, 515
        p(0) = X: p(1) = Y
        Win32.ClientToScreen mWnd, VarPtr(p(0))
        Win32.GetWindowRect mWnd, VarPtr(r(0))
        If inside Then
            If mItems.Count > 0 Then FocusHost
            mHeld = True: mMouseX = X: mMouseY = Y
            Win32.SetTimer mWnd, 65534, 400, 0
            Hover X, Y
        ElseIf p(0) < r(0) Or p(1) < r(1) Or p(0) >= r(2) Or p(1) >= r(3) Then
            Tell 3
        ElseIf X >= 0 And Y >= 0 Then
            ' (on its scroll bar: WM_NCLBUTTONDOWN)
            Win32.ReleaseCapture
            Win32.SendMessageW mWnd, 161, IIf(X >= w, 7, 6), (p(0) And 65535) Or CLngLng(p(1) And 65535) * 65536
            If Win32.IsWindowVisible(mWnd) <> 0 Then Win32.SetCapture mWnd
        End If
    Case 514
        If Not mHeld Or (inside And mItems.Count = 0) Then Exit Sub
        mHeld = False
        Win32.KillTimer mWnd, 65534
        Tell IIf(OnItem(X, Y), 1, 100)
    End Select
End Sub
