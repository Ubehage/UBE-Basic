VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EditState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One text box (EditBox.bas): its text, how it is laid out, the selection, and what the messages do with them. Places in the text are counted
' in UTF-16 units from 0; places in the window are pixels of its client area. A box of a single line is one with one row.
Option Explicit

Private Const NOWHERE As Long = -20000    ' where the caret is while its row is not in the window

Private mWnd As LongLong
Private mText As EditText
Private mRows As EditRows
Private mMulti As Boolean
Private mWrap As Boolean
Private mThin As Boolean          ' it has a thin border, drawn inside
Private mFont As LongLong
Private mScalable As Boolean      ' the font is not made of pictures
Private mDc As LongLong           ' for measuring, between OpenDc and CloseDc
Private mOldFont As LongLong
Private mDcUses As Long
Private mAvg As Long              ' the average width of a letter
Private mHigh As Long             ' the height of a row
Private mLeftIn As Long           ' the margins
Private mRightIn As Long
Private mL As Long                ' where the text stands
Private mT As Long
Private mR As Long
Private mB As Long
Private mPlaced As Boolean        ' that is a program's choice (EM_SETRECT)
Private mBreaks As Boolean        ' EM_FMTLINES
Private mTabs() As Long           ' the tab stops, when a program has set them
Private mTabCount As Long
Private mSecret As Long           ' the character shown for every other one, or 0
Private mLimit As LongLong
Private mChanged As Boolean       ' EM_GETMODIFY
Private mFocus As Boolean
Private mAnchor As Long           ' the selection is between these two
Private mCaret As Long
Private mAfter As Boolean         ' the caret is at the end of a row that goes on in the next one, not at the start of that
Private mTop As Long              ' the first row in the window
Private mOff As Long              ' how far the text is moved to the left; a single line that goes from right to left: to the right
Private mFits As Boolean          ' a single line at the center or the right side is not wider than the window; before that mOff was mOldOff
Private mOldOff As Long
Private mWide As Long             ' the widest row there was, without wrapping
Private mTiming As Boolean        ' the timer runs that scrolls while the mouse is outside
Private mMouse As LongLong        ' where the mouse was last
Private mWheel As Long            ' what the wheel turned and did not scroll yet
Private mByWords As Boolean       ' the mouse selects whole words, and these two are the ends of the first of them
Private mWordA As Long
Private mWordB As Long
Private mUndoText As String       ' Undo puts this back at mUndoFrom
Private mUndoAt As Long           ' where text was taken away, or a later change was; -1: nothing was
Private mUndoFrom As Long         ' and takes away what stands between these
Private mUndoTo As Long
Private mCanUndo As Boolean
Private mTurns As Boolean         ' there are or were letters that go from right to left
Private mComposes As Boolean      ' an input method's text in the making stands in the text (InputMethods.bas)
Private mComposeAt As Long
Private mComposeLen As Long

' ---------------------------------------------------------------- the window

Friend Sub Start(ByVal hWnd As LongLong, ByVal Info As LongLong)
    Dim style As Long, none(0 To 1) As Long
    mWnd = hWnd
    Set mText = New EditText
    Set mRows = New EditRows
    style = MemLong(Info + 48)
    ' (WS_EX_RTLREADING; one that turns later stays as wide as it was)
    If (style And 4) <> 0 And (MemLong(Info + 72) And &H2000) <> 0 Then style = style And Not &H100080      ' WS_HSCROLL, ES_AUTOHSCROLL
    mMulti = (style And 4) <> 0
    mWrap = mMulti And ((style And 128) = 0 Or (style And 3) <> 0)
    mLimit = 30000
    If style And 32 Then mSecret = 42
    ' it draws a thin border itself, inside
    If (style And &H800000) <> 0 And (MemLong(Info + 72) And 512) = 0 Then mThin = True: style = style And Not &H800000
    Win32.SetWindowLongPtrW mWnd, -16, style
    mRows.Change 0, 0, VarPtr(none(0)), 1
    ForgetUndo
    ReadFont
End Sub

Friend Sub Finish()
    StopTimer
    mWnd = 0
End Sub

Private Function Style() As Long
    Style = Win32.GetWindowLongPtrW(mWnd, -16)
End Function

' Where the text stands: 0 at the left, 1 in the middle, 2 at the right side (ES_RIGHT, or WS_EX_RIGHT without ES_CENTER).
Private Function Side() As Long
    Side = Style() And 3
    If Side = 0 Then If (Win32.GetWindowLongPtrW(mWnd, -20) And &H1000) <> 0 Then Side = 2
End Function

Private Sub Tell(ByVal Code As Long)
    Win32.SendMessageW Win32.GetAncestor(mWnd, 1), 273, (Win32.GetWindowLongPtrW(mWnd, -12) And 65535) Or Code * 65536^, mWnd
End Sub

Private Sub OpenDc()
    mDcUses = mDcUses + 1
    If mDcUses > 1 Then Exit Sub
    mDc = Win32.GetDC(mWnd)
    mOldFont = Win32.SelectObject(mDc, TextFont())
End Sub

Private Sub CloseDc()
    mDcUses = mDcUses - 1
    If mDcUses > 0 Then Exit Sub
    Win32.SelectObject mDc, mOldFont
    Win32.ReleaseDC mWnd, mDc
End Sub

Private Function TextFont() As LongLong
    TextFont = mFont
    If mFont = 0 Then TextFont = Win32.GetStockObject(13)              ' SYSTEM_FONT
End Function

' ---------------------------------------------------------------- the font and the place of the text

' The height of a row and the average width of a letter, as the font has them.
Private Sub ReadFont()
    Dim tm(0 To 14) As Long, size(0 To 1) As Long, s As String
    s = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    OpenDc
    Win32.GetTextMetricsW mDc, VarPtr(tm(0))
    Win32.GetTextExtentPoint32W mDc, StrPtr(s), 52, VarPtr(size(0))
    CloseDc
    mHigh = Larger(tm(0), 1)
    mAvg = Larger((size(0) \ 26 + 1) \ 2, 1)
    mScalable = (tm(13) \ 16777216 And 6) <> 0                          ' tmPitchAndFamily: TMPF_VECTOR, TMPF_TRUETYPE
End Sub

Private Function RoomWide() As Long
    RoomWide = mR - mL
End Function

Private Function RowsShown() As Long
    RowsShown = (mB - mT) \ mHigh
    If RowsShown < 1 Then RowsShown = 1
End Function

' How wide the border is that the box draws itself, or the space inside Windows' one.
Private Function EdgeWide() As Long
    If mThin Then EdgeWide = 2
    If Win32.GetWindowLongPtrW(mWnd, -20) And 512 Then EdgeWide = 1     ' WS_EX_CLIENTEDGE
End Function

' The text fills the window, inside the border and the margins.
Private Sub PlaceText()
    Dim r(0 To 3) As Long
    Win32.GetClientRect mWnd, VarPtr(r(0))
    mPlaced = False
    PlaceIn VarPtr(r(0)), mLeftIn, mRightIn
End Sub

' The text goes into a rectangle: whole rows of it.
Private Sub PlaceIn(ByVal Rect As LongLong, ByVal LeftIn As Long, ByVal RightIn As Long)
    Dim edge As Long, top As Long, high As Long
    edge = EdgeWide()
    top = MemLong(Rect + 4)
    high = MemLong(Rect + 12) - top
    If high >= mHigh + 2 * edge Then top = top + edge: high = high - 2 * edge
    If mMulti Then
        If high < mHigh Then Exit Sub
        high = (high \ mHigh) * mHigh
    ElseIf high <= 0 Then
        Exit Sub
    ElseIf high > mHigh Then
        high = mHigh
    End If
    mL = MemLong(Rect) + edge + LeftIn: mT = top: mR = MemLong(Rect + 8) - edge - RightIn: mB = top + high
    If mR < mL Then mR = mL
End Sub

' ---------------------------------------------------------------- measuring

' How wide the N characters at At are, the first of which begins a row. Limit >= 0: only as many of them as end within it; N becomes their number.
Private Function Reach(ByVal At As Long, ByRef N As Long, ByVal Limit As Long) As Long
    Dim p As LongLong, i As Long, k As Long, x As Long, w As Long, size(0 To 1) As Long, s As String
    If N = 0 Then Exit Function
    OpenDc
    If mSecret <> 0 Then
        s = ChrW$(mSecret)
        Win32.GetTextExtentPoint32W mDc, StrPtr(s), 1, VarPtr(size(0))
        If Limit >= 0 And size(0) > 0 Then If N > Limit \ size(0) Then N = Limit \ size(0)
        Reach = N * size(0)
        CloseDc
        Exit Function
    End If
    p = mText.Slice(At, N)
    Do While i < N
        If MemInteger(p + i * 2) = 9 Then
            w = StopAfter(x)
            If Limit >= 0 And w > Limit Then Exit Do
            x = w
            i = i + 1
        ElseIf IsBreak(MemInteger(p + i * 2)) Then                       ' (one that ends no line has no width)
            i = i + 1
        Else
            k = Plain(p, i, N)
            If Limit >= 0 Then
                If k > (Limit - x) \ 2 + 16 Then k = (Limit - x) \ 2 + 16
                Win32.GetTextExtentExPointW mDc, p + i * 2, k, Limit - x, VarPtr(w), 0, VarPtr(size(0))
                If w < k Then
                    If w > 0 Then Win32.GetTextExtentPoint32W mDc, p + i * 2, w, VarPtr(size(0)): x = x + size(0)
                    i = i + w
                    Exit Do
                End If
            Else
                Win32.GetTextExtentPoint32W mDc, p + i * 2, k, VarPtr(size(0))
            End If
            x = x + size(0)
            i = i + k
        End If
    Loop
    CloseDc
    N = i
    Reach = x
End Function

' How many characters from At on stand before the next tab or line break.
Private Function Plain(ByVal Chars As LongLong, ByVal At As Long, ByVal N As Long) As Long
    Dim p As LongLong, last As LongLong, c As Long
    p = Chars + At * 2^
    last = Chars + N * 2^
    Do While p < last
        c = MemInteger(p)
        If c < 14 Then If c = 9 Or c = 10 Or c = 13 Then Exit Do
        p = p + 2
    Loop
    Plain = (p - Chars) \ 2 - At
End Function

Private Function IsBreak(ByVal Code As Long) As Boolean
    IsBreak = Code = 10 Or Code = 13
End Function

' The first tab stop behind X.
Private Function StopAfter(ByVal X As Long) As Long
    Dim i As Long, k As Long
    If mTabCount = 0 Then StopAfter = (X \ (8 * mAvg) + 1) * 8 * mAvg: Exit Function
    If mTabCount = 1 Then StopAfter = (X \ mTabs(0) + 1) * mTabs(0): Exit Function
    For i = 0 To mTabCount - 1
        If mTabs(i) > X Then StopAfter = mTabs(i): Exit Function
    Next
    i = mTabs(mTabCount - 1)                                             ' behind the last one the last distance goes on
    k = i - mTabs(mTabCount - 2)
    If k > 0 Then StopAfter = i + ((X - i) \ k + 1) * k Else StopAfter = X + 1
End Function

' ---------------------------------------------------------------- rows

' Where the characters of Row end, without the line end.
Private Function RowStop(ByVal Row As Long) As Long
    If Row >= mRows.Count - 1 Then RowStop = mText.Count: Exit Function
    RowStop = TextStop(mRows.StartOf(Row), mRows.StartOf(Row + 1))
End Function

' Without a line end (CR LF, or CR CR LF) before Last.
Private Function TextStop(ByVal First As Long, ByVal Last As Long) As Long
    TextStop = Last
    If Last - First < 2 Then Exit Function
    If mText.CodeAt(Last - 1) <> 10 Then Exit Function
    If mText.CodeAt(Last - 2) <> 13 Then Exit Function
    TextStop = Last - 2
    If Last - First > 2 Then If mText.CodeAt(Last - 3) = 13 Then TextStop = Last - 3
End Function

' Does a line end stand before Row?
Private Function IsHard(ByVal Row As Long) As Boolean
    IsHard = IsLineStart(mRows.StartOf(Row))
End Function

Private Function IsLineStart(ByVal At As Long) As Boolean
    If mMulti Then If mText.CodeAt(At - 1) = 10 Then IsLineStart = mText.CodeAt(At - 2) = 13
End Function

' The row after the one that begins at At, or -1; and how wide this one is. LineLast: where the row after the next line end begins, or -1 when
' there is none; it is looked for when it is not behind At.
Private Function RowAfter(ByVal At As Long, ByRef LineLast As Long, ByRef Wide As Long) As Long
    Dim last As Long, n As Long, k As Long
    If LineLast >= 0 And LineLast <= At Then
        k = At
        Do
            k = mText.LineFeed(k)
            If k >= mText.Count Then LineLast = -1: Exit Do
            k = k + 1
            If k - 2 >= At Then If mText.CodeAt(k - 2) = 13 Then LineLast = k: Exit Do
        Loop
    End If
    RowAfter = LineLast
    If LineLast < 0 Then last = mText.Count Else last = TextStop(At, LineLast)
    n = last - At
    If Not mWrap Then Wide = Reach(At, n, -1): Exit Function
    k = n
    Reach At, k, RoomWide()
    If k >= n Then Exit Function
    If k = 0 Then k = 1: If IsPair(At + 1) Then k = 2
    If IsWhite(mText.CodeAt(At + k)) Then k = k + 1
    If k >= n Then Exit Function
    RowAfter = At + k
    Do While RowAfter > At
        If IsWhite(mText.CodeAt(RowAfter - 1)) Then Exit Function
        If RowAfter < At + k Then If MayBreak(RowAfter) Then Exit Function
        RowAfter = RowAfter - 1
    Loop
    If k > 1 Then If IsPair(At + k) Then k = k - 1
    RowAfter = At + k
End Function

' Are the characters before and after At the two halves of one?
Private Function IsPair(ByVal At As Long) As Boolean
    If (mText.CodeAt(At) And &HFC00&) = &HDC00& Then IsPair = (mText.CodeAt(At - 1) And &HFC00&) = &HD800&
End Function

' May a row, or a word, begin at At?
Private Function MayBreak(ByVal At As Long) As Boolean
    Dim a As Long, b As Long
    a = mText.CodeAt(At - 1): b = mText.CodeAt(At)
    If IsWhite(b) Or IsBreak(b) Then Exit Function
    If IsWhite(a) Or IsBreak(a) Then
        MayBreak = True
    ElseIf mTurns Then
        MayBreak = BreaksTurned(At, a, b)
    Else
        MayBreak = EditBreak(a, b)
    End If
End Function

' The same where there are letters that go from right to left: those and what follows them up to the next other letter stay together, but Arabic
' ones begin a word after others.
Private Function BreaksTurned(ByVal At As Long, ByVal A As Long, ByVal B As Long) As Boolean
    Dim kind As Long, before As Long, i As Long
    kind = LetterKind(B)
    If kind = 1 Then Exit Function
    before = LetterKind(A)
    i = At - 1
    Do While (before = 0 Or (before = 3 And kind <> 2)) And i > 0
        i = i - 1
        If IsWhite(mText.CodeAt(i)) Or IsBreak(mText.CodeAt(i)) Then Exit Do
        before = LetterKind(mText.CodeAt(i))
    Loop
    If kind = 2 Then
        BreaksTurned = before <> 2
    ElseIf kind = 4 Or (kind = 0 And (LetterKind(A) = 0 Or LetterKind(A) = 3)) Or (before <> 1 And before <> 2) Then
        BreaksTurned = EditBreak(A, B)
    End If
End Function

Private Function IsWhite(ByVal Code As Long) As Boolean
    IsWhite = Code = 32 Or Code = 9
End Function

' N characters at At give way to the Added ones at Source. The rows are laid out again from the change on, until one begins where one did before.
Private Sub Change(ByVal At As Long, ByVal N As Long, ByVal Source As LongLong, ByVal Added As Long)
    Dim row As Long, till As Long, last As Boolean
    At = Smaller(At, mText.Count)                                        ' (a program can have changed the text in an event)
    N = Smaller(N, mText.Count - At)
    If Not mTurns And Added > 0 Then mTurns = HasRightToLeft(Source, Added)
    If Not mMulti Then mText.Change At, N, Source, Added: ShowRows 0, 0: Exit Sub
    If At = mCaret Then row = CaretRow() Else row = mRows.RowOf(At)
    till = mRows.RowOf(At + N) + 1
    If N > 0 And till < mRows.Count Then till = till + 1                 ' (one row more, as Windows)
    last = At + N = RowFinish(row)
    If last And Not IsWhite(mText.CodeAt(At)) Then last = IsWhite(mText.CodeAt(mRows.StartOf(row)))
    mText.Change At, N, Source, Added
    mRows.SetLength till, mText.Count
    ' what follows can fit in the row before now; but when a single character goes away, Windows
    ' looks only if that was the first one of the row, or one at its end next to a space
    If mWrap And N > 0 And row > 0 Then
        If Not IsHard(row) Then If N > 1 Or At = mRows.StartOf(row) Or last Then row = row - 1
    End If
    LayOut row, till
End Sub

' Row and those behind it, until one begins where the row Till or a later one does.
Private Sub LayOut(ByVal Row As Long, ByVal Till As Long)
    Dim s As Long, item As Long, lineEnd As Long, items() As Long, wide As Long
    ReDim items(0 To 63)
    s = mRows.StartOf(row)
    OpenDc
    Do
        If item > UBound(items) Then ReDim Preserve items(0 To item * 2 - 1)
        items(item) = s
        s = RowAfter(s, lineEnd, wide)
        If mText.Count = 0 Then mWide = 0
        If wide > mWide Then mWide = wide
        item = item + 1
        If s < 0 Then till = mRows.Count: Exit Do
        Do While till < mRows.Count
            If mRows.StartOf(till) >= s Then Exit Do
            till = till + 1
        Loop
        If till < mRows.Count Then If mRows.StartOf(till) = s Then Exit Do
    Loop
    CloseDc
    mRows.Change row, till - row, VarPtr(items(0)), item
    If till - row = item Then ShowRows row, till - 1 Else ShowRows row, 2147483647
End Sub

' All rows again: the window has another width, or the font changed.
Private Sub LayAll()
    mAfter = True
    mWide = 0
    If mMulti Then LayOut 0, mRows.Count
End Sub

' ---------------------------------------------------------------- places

' How far Row begins from the left side of the text.
Private Function Indent(ByVal Row As Long) As Long
    Dim k As Long, n As Long
    k = Side()
    If k = 0 Then Exit Function
    n = RowStop(Row) - RowStart(Row)
    Indent = RoomWide() - Reach(RowStart(Row), n, -1)
    If k = 1 Then Indent = (Indent - CLng(FromRight())) \ 2
    If Indent < 0 Then Indent = 0
End Function

Private Function RowFinish(ByVal Row As Long) As Long
    If Row < mRows.Count - 1 Then RowFinish = mRows.StartOf(Row + 1) Else RowFinish = mText.Count
End Function

' Does Row end at At, or later? (And does it begin before that?)
Private Function EndsIn(ByVal Row As Long, ByVal At As Long) As Boolean
    EndsIn = At > RowStart(Row) And At <= RowFinish(Row)
End Function

Private Function RowStart(ByVal Row As Long) As Long
    If mMulti Then RowStart = mRows.StartOf(Row)
End Function

Private Function RowCount() As Long
    RowCount = 1
    If mMulti Then RowCount = mRows.Count
End Function

Private Function RowOf(ByVal At As Long) As Long
    If mMulti Then RowOf = mRows.RowOf(At)
End Function

' The text as a whole goes from right to left (WS_EX_RTLREADING).
Private Function FromRight() As Boolean
    FromRight = (Win32.GetWindowLongPtrW(mWnd, -20) And &H2000) <> 0
End Function

' The characters of Row stand in another order than in the text.
Private Function IsTurned(ByVal Row As Long) As Boolean
    Dim s As Long, n As Long
    IsTurned = True
    If FromRight() Then Exit Function
    IsTurned = False
    If Not mTurns Then Exit Function
    s = RowStart(Row): n = RowStop(Row) - s
    If n > 0 And mSecret = 0 Then IsTurned = HasRightToLeft(mText.Slice(s, n), n)
End Function

' Where each of the N characters of Row stands, from the left side of its text: Longs, first the place of each, then the widths, then its level
' (see FontText.LevelsOf). Wide: of all together. The caller frees it; 0 for a row without characters.
Private Function CellsOf(ByVal Row As Long, ByRef N As Long, ByRef Wide As Long) As LongLong
    Dim s As Long, p As LongLong, x As Long, w As Long, i As Long, k As Long, j As Long, size(0 To 1) As Long, turned As Boolean, levels As LongLong
    Dim stars As String
    s = RowStart(Row): N = RowStop(Row) - s: Wide = 0
    If N = 0 Then Exit Function
    Wide = Reach(s, N, -1)
    turned = FromRight()
    CellsOf = MemAlloc(N * 13^ + 8)
    levels = CellsOf + N * 12^
    If mSecret <> 0 Then stars = String$(N, ChrW$(mSecret)): p = StrPtr(stars) Else p = mText.Slice(s, N)
    OpenDc
    Do While i < N
        k = 1
        If MemInteger(p + i * 2) = 9 Then
            w = StopAfter(x) - x
            MemLong(CellsOf + i * 4^) = 0: MemLong(CellsOf + (CLngLng(N) + i) * 4) = w: MemByte(levels + i) = -CLng(turned)
        ElseIf IsBreak(MemInteger(p + i * 2)) Then
            w = 0
            MemLong(CellsOf + i * 4^) = 0: MemLong(CellsOf + (CLngLng(N) + i) * 4) = 0: MemByte(levels + i) = -CLng(turned)
        Else
            k = Plain(p, i, N)
            Win32.GetTextExtentExPointW mDc, p + i * 2, k, 0, 0, CellsOf + (CLngLng(N) + i) * 4, VarPtr(size(0))
            For j = i + k - 1 To i + 1 Step -1
                MemLong(CellsOf + (CLngLng(N) + j) * 4) = MemLong(CellsOf + (CLngLng(N) + j) * 4) - MemLong(CellsOf + (CLngLng(N) + j - 1) * 4)
            Next
            PlacesOf p + i * 2, k, turned, CellsOf + (CLngLng(N) + i) * 4, CellsOf + i * 4^
            LevelsOf p + i * 2, k, turned, levels + i
            w = size(0)
        End If
        For j = i To i + k - 1
            MemLong(CellsOf + j * 4^) = MemLong(CellsOf + j * 4^) + IIf(turned, Wide - x - w, x)
        Next
        x = x + w
        i = i + k
    Loop
    CloseDc
End Function

' The caret before character At of a row stands where the one before it ends, on the left side of that when it goes from right to left; at the
' start of the row it stands where the first one begins.
Private Function CaretInCells(ByVal Cells As LongLong, ByVal N As Long, ByVal At As Long) As Long
    Dim i As Long, ends As Boolean
    If N = 0 Then Exit Function
    i = At
    If At > 0 Then i = At - 1: ends = True
    CaretInCells = MemLong(Cells + i * 4^)
    If ((MemByte(Cells + N * 12^ + i) And 1) = 0) = ends Then CaretInCells = CaretInCells + MemLong(Cells + (CLngLng(N) + i) * 4)
End Function

' From the start of the text of Row to the character At, before scrolling.
Private Function PlaceInRow(ByVal Row As Long, ByVal At As Long) As Long
    Dim s As Long, n As Long, cells As LongLong, wide As Long
    s = RowStart(Row)
    If At > RowStop(Row) Then At = RowStop(Row)
    n = At - s
    If IsTurned(Row) Then
        cells = CellsOf(Row, n, wide)
        PlaceInRow = Indent(Row) + CaretInCells(cells, n, At - s)
        MemFree cells
    Else
        PlaceInRow = Indent(Row) + Reach(s, n, -1)
    End If
End Function

Private Function XOf(ByVal Row As Long, ByVal At As Long) As Long
    XOf = mL + PlaceInRow(Row, At) - Shift()
End Function

' How far the text is moved to the left. (A single line from right to left that is wider than the window begins at the right side of that.)
Private Function Shift() As Long
    Dim all As Long
    Shift = mOff
    If mMulti Then Exit Function
    If Not FromRight() Then Exit Function
    all = WideAll() - RoomWide()
    If all > 0 Then Shift = all - mOff Else Shift = 0
End Function

Private Function YOf(ByVal Row As Long) As Long
    Dim y As LongLong
    y = mT + (CLngLng(Row) - mTop) * mHigh
    If y > 1000000000 Then y = 1000000000
    If y < -1000000000 Then y = -1000000000
    YOf = y
End Function

' The same in a row whose characters stand in another order; X: from the left side of its text.
Private Function CharInCells(ByVal Row As Long, ByVal X As Long) As Long
    Dim cells As LongLong, n As Long, wide As Long, i As Long, best As Long, r As Long, far As Long, half As Long
    CharInCells = RowStart(Row)
    cells = CellsOf(Row, n, wide)
    If X < 0 Or X > wide Then
        If (X < 0) = FromRight() Then CharInCells = CharInCells + n
    ElseIf n > 0 Then
        best = -1
        For i = 0 To n - 1                                               ' the first one from the left whose right side is not before X
            r = MemLong(cells + i * 4^) + MemLong(cells + (CLngLng(n) + i) * 4)
            If r >= X And MemLong(cells + (CLngLng(n) + i) * 4) > 0 Then If best < 0 Or r < far Then best = i: far = r
        Next
        If best < 0 Then best = 0
        half = (MemLong(cells + (CLngLng(n) + best) * 4) + 1) \ 2
        If (MemByte(cells + n * 12^ + best) And 1) = 0 Then far = X - MemLong(cells + best * 4^) Else far = far - X
        If far >= half Then
            best = best + 1
            Do While best < n
                If Not IsInside(CharInCells + best) Then Exit Do
                best = best + 1
            Loop
        End If
        CharInCells = CharInCells + best
    End If
    MemFree cells
End Function

' The place between two characters of Row that is nearest to X.
Private Function CharAt(ByVal Row As Long, ByVal X As Long) As Long
    Dim s As Long, n As Long, all As Long, w As Long, more As Long
    s = RowStart(Row)
    all = RowStop(Row) - s
    X = X - mL + Shift() - Indent(Row)
    If IsTurned(Row) Then CharAt = CharInCells(Row, X): Exit Function
    If X <= 0 Then CharAt = s: Exit Function
    n = all
    OpenDc
    w = Reach(s, n, X)
    If n < all Then
        more = n + 1
        If more < all Then If IsPair(s + more) Then more = more + 1
        If X - w >= (Reach(s, more, -1) - w + 1) \ 2 Then n = more
    End If
    CloseDc
    CharAt = s + n
End Function

Private Function RowAt(ByVal Y As Long) As Long
    If Y <= mT Then Y = mT - 1                                           ' (Windows counts the first line of pixels to what is above)
    RowAt = NearRow(mTop + Int((Y - mT) / mHigh))
End Function

' Row when it is in the window or just outside, otherwise the one just outside on that side.
Private Function NearRow(ByVal Row As Long) As Long
    NearRow = Row
    If Row > mTop + RowsShown() Then NearRow = mTop + RowsShown()
    If Row < mTop Then NearRow = mTop - 1
    If NearRow < 0 Then NearRow = 0
    If NearRow > RowCount() - 1 Then NearRow = RowCount() - 1
End Function

Private Function CaretRow() As Long
    CaretRow = RowOf(mCaret)
    If mAfter And CaretRow > 0 Then If RowStart(CaretRow) = mCaret Then If Not IsHard(CaretRow) Then CaretRow = CaretRow - 1
End Function

Private Function First() As Long
    First = mAnchor
    If mCaret < mAnchor Then First = mCaret
End Function

Private Function Last() As Long
    Last = mAnchor
    If mCaret > mAnchor Then Last = mCaret
End Function

' ---------------------------------------------------------------- the caret

Private Sub PutCaret()
    Dim row As Long, x As Long, y As Long, most As Long
    If Not mFocus Then Exit Sub
    row = CaretRow()
    If row < mTop Or row >= mTop + RowsShown() Then Win32.SetCaretPos NOWHERE, NOWHERE: Exit Sub
    x = XOf(row, mCaret)
    y = YOf(row)
    If mMulti Then
        most = mR - 1
    Else
        most = mAvg \ 4
        If most > 2 Then most = 2
        most = mR - 1 - most
    End If
    If x > mR + 1 And Not mWrap Or x < mL Then Win32.SetCaretPos NOWHERE, NOWHERE: Exit Sub
    If x > most Then x = most
    Win32.SetCaretPos x, y
End Sub

' ---------------------------------------------------------------- scrolling

Private Function MostOff() As Long
    If mMulti Then If Not mWrap Then MostOff = mWide - RoomWide() + 1
    If MostOff < 0 Then MostOff = 0
End Function

Private Function MostTop() As Long
    MostTop = RowCount() - RowsShown()
    If MostTop < 0 Then MostTop = 0
End Function

Private Sub ScrollTo(ByVal Row As Long, ByVal Off As Long, Optional ByVal Quiet As Boolean)
    Dim down As Boolean, aside As Boolean
    down = Row <> mTop
    aside = Off <> mOff
    If Not down And Not aside Then Exit Sub
    mTop = Row
    mOff = Off
    SetBars
    ShowAll
    If mMulti And Not Quiet Then
        If down Then Tell &H602
        If aside Then Tell &H601
    End If
    PutCaret
End Sub

Private Function WideAll() As Long
    Dim n As Long
    n = mText.Count
    WideAll = Reach(0, n, -1)
End Function

' How far a single line is moved now: not at all while it is at the center or the right side and fits; afterwards it is where it was before.
Private Function OffNow() As Long
    Dim kind As Long
    OffNow = mOff
    kind = Side()
    If mMulti Or kind = 0 Then Exit Function
    If mFits Then OffNow = mOldOff
    mFits = WideAll() - RoomWide() <= (kind And 1)
    If mFits Then mOldOff = OffNow: OffNow = 0
End Function

' Scrolls to the caret. Still: unless that is needed it stays as it is seen. Aside: not up or down.
Private Sub Follow(Optional ByVal Still As Boolean, Optional ByVal Aside As Boolean)
    Dim row As Long, x As Long, w As Long, top As Long, off As Long, all As Long
    row = CaretRow()
    top = mTop
    If row < top And Not Aside Then top = row
    If row > top + RowsShown() - 1 And Not Aside Then top = row - RowsShown() + 1
    off = mOff
    w = RoomWide()
    If mMulti Then
        If Not mWrap And mWide > w Then
            x = PlaceInRow(row, mCaret) - off
            If x < 0 Then
                off = off - ((w \ 3 - x) \ mAvg) * mAvg
                If off < 0 Then off = 0
            ElseIf x > w Then
                off = off + ((x - w + w \ 3) \ mAvg) * mAvg
                If off > MostOff() Then off = MostOff()
            End If
        End If
    Else
        x = PlaceInRow(0, mCaret)
        all = WideAll() - w
        If FromRight() Then x = all + w + Indent(0) - x
        off = OffNow()
        If mFits Then
        ElseIf x - off < 0 Then
            off = x + IIf(FromRight(), w * 3 \ 4 - mR, mL - w \ 4)          ' (the caret comes a quarter from the end of the window)
            If off > all And (Side() <> 0 Or all > 0) Then off = all
            If off < 0 Then off = 0
        ElseIf x - off > w Then
            off = x + IIf(FromRight(), w \ 4 - mR, mL - w * 3 \ 4)
            If off > all Then off = all
        ElseIf off > all And all > 0 Then
            off = all                                   ' the end of the text stays at the right side
        End If
    End If
    ScrollTo top, off
    If Not Still Then PutCaret
End Sub

Private Sub SetBars()
    Dim s(0 To 6) As Long
    If Not mMulti Then Exit Sub
    s(0) = 28: s(1) = 15                                                 ' SIF_RANGE, SIF_PAGE, SIF_POS, SIF_DISABLENOSCROLL
    If Style() And &H200000 Then
        s(3) = RowCount() - 1: s(4) = (mB - mT) \ mHigh: s(5) = mTop
        Win32.SetScrollInfo mWnd, 1, VarPtr(s(0)), 1
    End If
    If (Style() And &H100000) <> 0 And Not mWrap Then
        s(3) = mWide: s(4) = RoomWide(): s(5) = mOff
        Win32.SetScrollInfo mWnd, 0, VarPtr(s(0)), 1
    End If
End Sub

' SB_... for the rows; the answer is how many it went.
Private Function ScrollRows(ByVal Code As Long, ByVal Where As Long) As Long
    Dim n As Long, page As Long
    page = RowsShown() - 1
    If page < 1 Then page = 1
    Select Case Code
    Case 0: n = mTop - 1
    Case 1: n = mTop + 1
    Case 2: n = mTop - page
    Case 3: n = mTop + page
    Case 4, 5: n = Where
    Case 6
    Case 7: n = MostTop()
    Case Else: Exit Function
    End Select
    If n > MostTop() Then n = MostTop()
    If n < 0 Then n = 0
    ScrollRows = n - mTop
    ScrollTo n, mOff, Code = 5
End Function

Private Function ScrollAside(ByVal Code As Long, ByVal Where As Long) As Long
    Dim n As Long, page As Long
    page = RoomWide() - 1
    Select Case Code
    Case 0: n = mOff - mAvg
    Case 1: n = mOff + mAvg
    Case 2: n = mOff - page
    Case 3: n = mOff + page
    Case 4, 5: n = Where
    Case 6
    Case 7: n = MostOff()
    Case Else: Exit Function
    End Select
    If n > MostOff() Then n = MostOff()
    If n < 0 Then n = 0
    ScrollAside = n - mOff
    ScrollTo mTop, n, Code = 5
End Function

Private Function Moved(ByVal N As Long) As LongLong
    If N <> 0 Then Moved = 65536 + (N And 65535)
End Function

' ---------------------------------------------------------------- drawing

Private Sub ShowAll()
    If mWnd <> 0 Then Win32.InvalidateRect mWnd, 0, 1
End Sub

Private Sub ShowRows(ByVal A As Long, ByVal B As Long)
    Dim r(0 To 3) As Long
    If B > mTop + RowsShown() Then B = mTop + RowsShown()
    If A < mTop Then A = mTop
    If B < A Or mWnd = 0 Then Exit Sub
    r(0) = mL - mLeftIn: r(1) = YOf(A): r(2) = mR + mRightIn: r(3) = YOf(B + 1)
    Win32.InvalidateRect mWnd, VarPtr(r(0)), 0
End Sub

' The brush and the colors that the parent wants.
Private Function AskColors(ByVal Dc As LongLong) As LongLong
    AskColors = Win32.SendMessageW(Win32.GetAncestor(mWnd, 1), IIf(Win32.IsWindowEnabled(mWnd) = 0 Or (Style() And 2048) <> 0, 312, 307), Dc, mWnd)
End Function

Private Sub EraseAll(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, k As Long
    k = Win32.SaveDC(Dc)
    Win32.GetClientRect mWnd, VarPtr(r(0))
    Win32.FillRect Dc, VarPtr(r(0)), AskColors(Dc)
    Win32.RestoreDC Dc, k
End Sub

Private Sub Paint(ByVal Dc As LongLong, ByVal Top As Long, ByVal Bottom As Long)
    Dim r(0 To 3) As Long, k As Long, brush As LongLong, back As LongLong, row As Long, a As Long, b As Long
    k = Win32.SaveDC(Dc)
    Win32.SelectObject Dc, TextFont()
    brush = AskColors(Dc)
    If mThin Then
        Win32.GetClientRect mWnd, VarPtr(r(0))
        Win32.FrameRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(6)      ' COLOR_WINDOWFRAME
    End If
    If Win32.IsWindowEnabled(mWnd) = 0 Then Win32.SetTextColor Dc, Win32.GetSysColor(17)      ' COLOR_GRAYTEXT
    row = Win32.SetBkColor(Dc, 0)
    Win32.SetBkColor Dc, row
    back = Win32.CreateSolidBrush(row)
    If mFocus Or (Style() And 256) <> 0 Then a = First(): b = Last()     ' ES_NOHIDESEL
    For row = mTop To mTop + RowsShown() - 1
        If YOf(row) >= Bottom Then Exit For
        If YOf(row + 1) > Top Then PaintRow Dc, row, brush, back, a, b
    Next
    Win32.DeleteObject back
    Win32.RestoreDC Dc, k
End Sub

' A row, with the part between A and B selected. Back is the brush behind the text and on the left margin, Brush the one for the rest.
Private Sub PaintRow(ByVal Dc As LongLong, ByVal Row As Long, ByVal Brush As LongLong, ByVal Back As LongLong, ByVal A As Long, ByVal B As Long)
    Dim s As Long, e As Long, x As Long, r(0 To 3) As Long, k As Long, edge As Long
    k = Win32.SaveDC(Dc)
    edge = mR + mRightIn
    If mComposeLen > 0 Then A = mComposeAt: B = A + mComposeLen
    r(0) = mL - mLeftIn: r(1) = YOf(Row): r(2) = edge: r(3) = r(1) + mHigh
    If r(3) > mB Then r(3) = mB
    Win32.FillRect Dc, VarPtr(r(0)), Brush
    If Row < RowCount() Then
        s = RowStart(Row): e = RowStop(Row)
        x = mL + Indent(Row) - Shift()
        ' the first and the last letter may stand out into the margin, but not where the text goes on there
        If mMulti And Not mWrap Then If mOff < MostOff() Then edge = mR
        r(2) = edge
        If x < mL And Side() = 0 And (mMulti Or Not FromRight()) Then r(0) = mL
        Win32.FillRect Dc, VarPtr(r(0)), Back
        Win32.IntersectClipRect Dc, r(0), r(1), r(2), r(3)
        If s < e Then PaintText Dc, x, r(1), s, e
        If A < s Then A = s
        If B > e Then B = e
        If A < B Then
            Win32.SetBkColor Dc, Win32.GetSysColor(13)                   ' COLOR_HIGHLIGHT, COLOR_HIGHLIGHTTEXT
            If Win32.IsWindowEnabled(mWnd) <> 0 Then Win32.SetTextColor Dc, Win32.GetSysColor(14)
            If IsTurned(Row) Then
                PaintParts Dc, x, r, s, e, A - s, B - s, Row
            Else
                r(0) = XOf(Row, A): r(2) = XOf(Row, B) + 1
                PaintLit Dc, x, r, s, e
            End If
        End If
    End If
    Win32.RestoreDC Dc, k
End Sub

' The selected characters from A to B of a row in which they do not all stand together: each part that does.
Private Sub PaintParts(ByVal Dc As LongLong, ByVal X As Long, R() As Long, ByVal S As Long, ByVal E As Long, ByVal A As Long, ByVal B As Long, _
    ByVal Row As Long)
    Dim cells As LongLong, n As Long, wide As Long, i As Long, a1 As Long, b1 As Long, w As Long, open1 As Boolean
    cells = CellsOf(Row, n, wide)
    For i = A To B
        If i < B Then
            a1 = X + MemLong(cells + i * 4^): w = MemLong(cells + (CLngLng(n) + i) * 4): b1 = a1 + w
            If open1 And a1 = R(2) Then R(2) = b1: GoTo Following
            If open1 And b1 = R(0) Then R(0) = a1: GoTo Following
        End If
        If open1 Then R(2) = R(2) + 1: PaintLit Dc, X, R, S, E
        R(0) = a1: R(2) = b1
        open1 = w > 0
Following:
    Next
    MemFree cells
End Sub

Private Sub PaintLit(ByVal Dc As LongLong, ByVal X As Long, R() As Long, ByVal S As Long, ByVal E As Long)
    Dim k As Long
    k = Win32.SaveDC(Dc)
    Win32.IntersectClipRect Dc, R(0), R(1), R(2), R(3)
    Win32.FillRect Dc, VarPtr(R(0)), Win32.GetSysColorBrush(13)
    PaintText Dc, X, R(1), S, E
    Win32.RestoreDC Dc, k
End Sub

' The characters from S to E, of which the first stands at X: only those that can be seen.
Private Sub PaintText(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal S As Long, ByVal E As Long)
    Dim p As LongLong, i As Long, j As Long, n As Long, w As Long, size(0 To 1) As Long, t As String, turned As Boolean, wide As Long
    n = E - S
    turned = FromRight()
    If turned Then Win32.SetTextAlign Dc, 256: wide = Reach(S, n, -1)    ' TA_RTLREADING
    If mSecret <> 0 Then
        t = String$(n, ChrW$(mSecret))
        Win32.TextOutW Dc, X, Y, StrPtr(t), n
        Exit Sub
    End If
    p = mText.Slice(S, n)
    Do While i < n
        If MemInteger(p + i * 2) = 9 Then
            w = StopAfter(w)
            i = i + 1
        ElseIf IsBreak(MemInteger(p + i * 2)) Then
            i = i + 1
        Else
            j = i + Plain(p, i, n)
            Win32.SetBkMode Dc, IIf(i > 0 Or j < n, 1, 2)                ' TRANSPARENT, OPAQUE: as Windows, whose colors differ a little by that
            If j < n Or turned Then Win32.GetTextExtentPoint32W Dc, p + i * 2, j - i, VarPtr(size(0))
            Win32.TextOutW Dc, X + IIf(turned, wide - w - size(0), w), Y, p + i * 2, j - i
            w = w + size(0)
            i = j
        End If
        If X + w > mR And Not turned Then Exit Do
    Loop
End Sub

Private Sub PaintWindow()
    Dim ps(0 To 8) As LongLong, dc As LongLong
    dc = Win32.BeginPaint(mWnd, VarPtr(ps(0)))
    Paint dc, MemLong(VarPtr(ps(0)) + 16), MemLong(VarPtr(ps(0)) + 24)
    Win32.EndPaint mWnd, VarPtr(ps(0))
    PutCaret
End Sub

' ---------------------------------------------------------------- the selection

' From Anchor to Caret; After: see mAfter.
Private Sub SelectFrom(ByVal Anchor As Long, ByVal Caret As Long, Optional ByVal After As Boolean)
    Dim a As Long, b As Long
    a = First(): b = Last()
    mAnchor = Smaller(Anchor, mText.Count): mCaret = Smaller(Caret, mText.Count): mAfter = After
    ShowBetween a, First()
    ShowBetween b, Last()
End Sub

Private Sub ShowBetween(ByVal A As Long, ByVal B As Long)
    If A < B Then ShowRows RowOf(A), RowOf(B) Else If B < A Then ShowRows RowOf(B), RowOf(A)
End Sub

Private Sub MoveTo(ByVal At As Long, ByVal Extend As Boolean, Optional ByVal After As Boolean)
    If Extend Then SelectFrom mAnchor, At, After Else SelectFrom At, At, After
    Follow
End Sub

Private Sub StepTo(ByVal At As Long, ByVal Extend As Boolean)
    If At <> mCaret Or (mAnchor <> mCaret And Not Extend) Then MoveTo At, Extend
End Sub

' The place after or before At where the caret can be.
Private Function NextPlace(ByVal At As Long) As Long
    Dim row As Long
    If At >= mText.Count Then NextPlace = At: Exit Function
    NextPlace = At + 1
    If mMulti Then
        row = RowOf(At)
        If At >= RowStop(row) And row < RowCount() - 1 Then NextPlace = RowStart(row + 1): Exit Function
    End If
    Do While NextPlace < mText.Count
        If Not IsInside(NextPlace) Then Exit Do
        NextPlace = NextPlace + 1
    Loop
End Function

Private Function PlaceBefore(ByVal At As Long) As Long
    Dim row As Long
    If At <= 0 Then Exit Function
    PlaceBefore = At - 1
    If mMulti Then
        row = RowOf(At)
        If RowStart(row) = At Then If IsHard(row) Then PlaceBefore = RowStop(row - 1): Exit Function
    End If
    Do While PlaceBefore > 0
        If Not IsInside(PlaceBefore) Then Exit Do
        PlaceBefore = PlaceBefore - 1
    Loop
End Function

' Is At within what looks like one character?
Private Function IsInside(ByVal At As Long) As Boolean
    If mText.CodeAt(At) = 10 Then IsInside = mText.CodeAt(At - 1) = 13: Exit Function
    If mText.CodeAt(At) = 13 And mText.CodeAt(At + 1) = 10 Then IsInside = mText.CodeAt(At - 1) = 13: Exit Function
    IsInside = IsPair(At)
    If Not IsInside Then IsInside = EditJoins(mText.CodeAt(At))
End Function

Private Function WordAfter(ByVal At As Long) As Long
    If mSecret <> 0 Then WordAfter = mText.Count: Exit Function
    WordAfter = SkipWhite(At)
    If LineEnd(WordAfter) > 0 Then
        WordAfter = WordAfter + LineEnd(WordAfter)
        Do While IsWhite(mText.CodeAt(WordAfter)) And Not (IsStop(WordAfter) And IsWhite(mText.CodeAt(WordAfter - 1)))
            WordAfter = WordAfter + 1
        Loop
    Else
        WordAfter = NextStop(WordAfter)
    End If
End Function

Private Function NextStop(ByVal At As Long) As Long
    NextStop = At
    If LineEnd(At) > 0 Then Exit Function
    Do While NextStop < mText.Count
        NextStop = NextStop + 1
        If IsStop(NextStop) Or LineEnd(NextStop) > 0 Then Exit Do
    Loop
End Function

Private Function SkipWhite(ByVal At As Long) As Long
    Do While IsWhite(mText.CodeAt(At))
        At = At + 1
    Loop
    SkipWhite = At
End Function

' How many characters the line end at At has: CR LF, CR CR LF, or what is left of that; 0 when there is none.
Private Function LineEnd(ByVal At As Long) As Long
    If Not mMulti Then Exit Function
    Do While mText.CodeAt(At + LineEnd) = 13
        LineEnd = LineEnd + 1
        If LineEnd > 2 Then LineEnd = 0: Exit Function
    Loop
    If mText.CodeAt(At + LineEnd) = 10 And mText.CodeAt(At + LineEnd - 1) = 13 Then LineEnd = LineEnd + 1 Else LineEnd = 0
End Function

' Does the caret stop at At when it goes by words?
Private Function IsStop(ByVal At As Long) As Boolean
    Dim a As Long, b As Long
    a = mText.CodeAt(At - 1): b = mText.CodeAt(At)
    If b = 13 Then IsStop = a <> 13: Exit Function                       ' (line breaks can stand inside a row)
    If a = 13 Then IsStop = b <> 10 And Not IsWhite(b): Exit Function
    If a = 10 Or b = 10 Then IsStop = a = 10 And Not IsWhite(b) Or IsWhite(a): Exit Function
    If IsPair(At) Then Exit Function
    IsStop = MayBreak(At)
    If Not IsStop Then IsStop = mText.CodeAt(At) = 9 And mText.CodeAt(At - 1) = 32
End Function

Private Function WordBefore(ByVal At As Long) As Long
    If mSecret <> 0 Or At = 0 Then Exit Function
    WordBefore = PlaceBefore(At)
    If IsLineStart(At) Then Exit Function
    Do While WordBefore > 0
        If IsLineStart(WordBefore) Then
            If IsWhite(mText.CodeAt(WordBefore)) Then WordBefore = PlaceBefore(WordBefore)
            Exit Do
        End If
        If IsStop(WordBefore) Then Exit Do
        WordBefore = WordBefore - 1
    Loop
End Function

' ---------------------------------------------------------------- changes

' N characters at At give way to Text. Undo can bring them back; what is typed one after the other it takes away at once.
Private Sub Record(ByVal At As Long, ByVal N As Long, ByVal Text As String, Optional ByVal Typed As Boolean)
    Dim added As Long
    added = Len(Text)
    If N > 0 Then
        If Typed And mCanUndo And mUndoTo = mUndoFrom And At + N = mUndoAt Then
            mUndoText = mText.Part(At, N) & mUndoText: mUndoAt = At: mUndoFrom = At: mUndoTo = At
        ElseIf Typed And mCanUndo And mUndoTo = mUndoFrom And At = mUndoAt Then
            mUndoText = mUndoText & mText.Part(At, N)
        Else
            mUndoText = mText.Part(At, N): mUndoAt = At: mUndoFrom = At: mUndoTo = At
        End If
    End If
    If added > 0 Then
        If N > 0 Or Typed And mCanUndo And mUndoTo = At And mUndoTo > mUndoFrom Then
        ElseIf Typed And mCanUndo And mUndoAt = At And mUndoText <> "" Then
            mUndoFrom = At: mUndoTo = At                                 ' (what went away there comes back too)
        Else
            If Not Typed Then mUndoAt = -1 Else If mUndoAt >= 0 Then mUndoAt = At
            mUndoText = "": mUndoFrom = At: mUndoTo = At
        End If
        mUndoTo = mUndoTo + added
    End If
    mCanUndo = True
    mChanged = True
    Exchange At, N, Text
End Sub

' N characters at At give way to Text, and the caret goes behind it. In several lines that is done, and told, in two steps.
Private Sub Exchange(ByVal At As Long, ByVal N As Long, ByVal Text As String)
    If mMulti And N > 0 And Text <> "" Then
        Change At, N, 0, 0
        SelectFrom At, At, True
        Told
        N = 0
    End If
    Change At, N, StrPtr(Text), Len(Text)
    SelectFrom At + Len(Text), At + Len(Text), True
End Sub

Private Sub ForgetUndo()
    mUndoText = "": mUndoFrom = 0: mUndoTo = 0: mUndoAt = -1: mCanUndo = False
End Sub

Private Sub Undo()
    Dim s As String, t As String, at As Long, n As Long, all As Long
    If Not mCanUndo Or (Style() And 2048) <> 0 Then Exit Sub
    s = mUndoText
    all = Len(s)
    at = mUndoFrom
    n = mUndoTo - mUndoFrom
    t = mText.Part(mUndoFrom, n)
    mUndoText = t: mUndoFrom = at
    mChanged = True
    SelectFrom at, at + n                                                ' (Windows shows the place first)
    Follow
    If n > 0 Then Change at, n, 0, 0
    SelectFrom at, at
    If Not mMulti Then Follow Else If n > 0 And s <> "" Then Told
    s = Fitting(s, mText.Count)
    mUndoTo = at + Len(s)
    If all > 0 And s = "" And t = "" Then ForgetUndo
    If mMulti Then
        Exchange at, 0, s
        If s <> "" Or all = 0 Then Told
        If all > 0 Then SelectFrom at, at + all: Follow
        If Len(s) < all Then TellFull
    Else
        If Len(s) < all Then TellFull
        Exchange at, 0, s
        If all = 0 Then at = Larger(mUndoAt, 0)                          ' (Windows' way)
        SelectFrom at, at + all
        Told
    End If
    If t <> "" Then mUndoAt = mUndoFrom
End Sub

' As much of Text as the limit leaves room for beside Kept characters. Half a line end does not stay.
Private Function Fitting(ByVal Text As String, ByVal Kept As Long) As String
    Dim room As LongLong
    Fitting = Text
    room = mLimit - Kept
    If Len(Text) <= room Then Exit Function
    If mMulti And room > 0 Then If Mid$(Text, room, 2) = vbCrLf Then room = room - 1
    If room > 0 Then Fitting = Left$(Text, room) Else Fitting = ""
End Function

' After a change: the parent hears of it before and after it is seen.
Private Sub Told()
    AfterChange
    Tell &H400
    Follow
    Tell &H300
End Sub

' The bars and the first row fit the text again.
Private Sub AfterChange(Optional ByVal AsideFirst As Boolean)
    If Not mMulti Then Exit Sub
    If AsideFirst Then FitAside
    If mTop > MostTop() Then
        mTop = MostTop()
        ShowAll
        PutCaret
        If mText.Count > 0 Then Tell &H602
    End If
    FitAside
    SetBars
End Sub

Private Sub FitAside()
    If mOff <= MostOff() Then Exit Sub
    mOff = MostOff()
    ShowAll
    PutCaret
    If mText.Count > 0 Then Tell &H601
End Sub

' Text takes the place of the selection, as far as there is room for it.
Private Sub Insert(ByVal Text As String, Optional ByVal Typed As Boolean)
    Dim all As Long, over As Boolean, twice As Boolean
    all = Len(Text)
    Text = Fitting(Cased(Text), mText.Count - (Last() - First()))
    over = Len(Text) < all
    If over Then
        twice = Text = "" And Not Typed And First() <> Last()
        If Not mMulti Then TellFull twice
    End If
    If First() <> Last() Or Text <> "" Then
        Record First(), Last() - First(), Text, Typed
        If twice Then ForgetUndo
        Told
    End If
    If over And mMulti Then TellFull twice
End Sub

' EN_MAXTEXT; Windows tells it twice when a program adds text and there is no room at all.
Private Sub TellFull(Optional ByVal Twice As Boolean)
    Tell &H501
    If Twice Then Tell &H501
End Sub

Private Sub Remove(ByVal At As Long, ByVal N As Long)
    If N <= 0 Then Exit Sub
    Record At, N, "", True
    Told
End Sub

' The N characters at Source are the text, and everything begins anew.
Private Sub SetAll(ByVal Source As LongLong, ByVal N As Long)
    Dim s As String
    mWide = 0
    mOldOff = 0
    mComposes = False: mComposeLen = 0
    If Style() And 24 Then s = Cased(TextFrom(Source)): Source = StrPtr(s)
    Change 0, mText.Count, Source, N
    ForgetUndo
    mAnchor = 0: mCaret = 0: mAfter = False: mTop = 0: mOff = 0: mChanged = False
    AfterChange
    ShowAll                                                              ' (the caret stays where it is seen until something moves it, as in Windows)
End Sub

Private Function LengthAt(ByVal Text As LongLong) As Long
    If Text = 0 Then Exit Function
    Do While MemInteger(Text + LengthAt * 2^) <> 0
        LengthAt = LengthAt + 1
    Loop
End Function

' ---------------------------------------------------------------- keys

Private Function IsDown(ByVal Key As Long) As Boolean
    IsDown = Win32.GetKeyState(Key) < 0
End Function

Private Sub KeyDown(ByVal Key As Long)
    Dim shift As Boolean, ctrl As Boolean, row As Long
    If Win32.GetCapture() = mWnd Then Exit Sub                           ' while the mouse selects, keys do nothing
    shift = IsDown(16): ctrl = IsDown(17)
    If Key = 37 Or Key = 39 Then If FromRight() Then Key = 76 - Key
    If Not mMulti Then If Key = 38 Then Key = 37 Else If Key = 40 Then Key = 39
    row = CaretRow()
    Select Case Key
    Case 37: If ctrl Then StepTo WordBefore(mCaret), shift Else StepTo PlaceBefore(mCaret), shift
    Case 39: If ctrl Then StepTo WordAfter(mCaret), shift Else StepTo NextPlace(mCaret), shift
    Case 36: If ctrl Then MoveTo 0, shift Else MoveTo RowStart(row), shift
    Case 35: If ctrl Then MoveTo mText.Count, shift Else ToEnd row, shift
    Case 38: If Not ctrl Then ToRow row - 1, shift
    Case 40: If Not ctrl Then ToRow row + 1, shift
    Case 33, 34: PageKey Key - 31, shift, ctrl
    Case 46: DeleteKey shift, ctrl
    Case 9: If mMulti And ctrl And Not shift And (Style() And 2048) = 0 Then Insert vbTab, True      ' (no WM_CHAR comes for it)
    Case 45
        If ctrl And Not shift Then Ask 769                               ' WM_COPY, WM_PASTE
        If shift And Not ctrl Then Ask 770
    End Select
    If mMulti And Not ctrl And (Key = 33 Or Key = 34 Or Key = 38 Or Key = 40) Then TakeFocus
End Sub

Private Sub ToEnd(ByVal Row As Long, ByVal Extend As Boolean)
    MoveTo RowStop(Row), Extend, True
End Sub

Private Sub ToRow(ByVal Row As Long, ByVal Extend As Boolean)
    Row = NearRow(Row)
    If Row = CaretRow() And Not IsTurned(Row) Then MoveTo mCaret, Extend, mAfter Else MoveToX Row, XOf(CaretRow(), mCaret), Extend
End Sub

' To the place of Row that is nearest to X; the caret stays in that row.
Private Sub MoveToX(ByVal Row As Long, ByVal X As Long, ByVal Extend As Boolean)
    Dim at As Long
    at = CharAt(Row, X)
    MoveTo at, Extend, at > RowStart(Row)
End Sub

Private Sub PageKey(ByVal Code As Long, ByVal Extend As Boolean, ByVal Ctrl As Boolean)
    Dim row As Long, x As Long, n As Long
    If Not mMulti Then Exit Sub
    If Ctrl Then                                                         ' (Ctrl+PgUp goes to the right end, as in Windows)
        ScrollBy 0, IIf(Code = 2, MostOff(), RoomWide() \ mAvg - 1)
        Exit Sub
    End If
    mAfter = False
    row = CaretRow()
    x = XOf(row, mCaret)
    n = ScrollRows(Code, 0)
    row = NearRow(row + n)
    MoveToX row, x, Extend
End Sub

Private Sub DeleteKey(ByVal Shift As Boolean, ByVal Ctrl As Boolean)
    Dim till As Long
    If Style() And 2048 Then Exit Sub
    If mAnchor <> mCaret Then
        If Shift Then AskCut Else Remove First(), Last() - First()
        Exit Sub
    End If
    If Shift Then Exit Sub
    If Ctrl Then till = RowStop(CaretRow()) Else till = NextPlace(mCaret)
    Remove mCaret, till - mCaret
End Sub

Private Sub KeyChar(ByVal Code As Long)
    Dim kind As Long, s As String
    If Win32.GetCapture() = mWnd Then Exit Sub
    kind = Style()
    Select Case Code
    Case 3: Ask 769: Exit Sub
    Case 1: If Not mMulti Then SelectFrom 0, mText.Count: Follow
        Exit Sub
    Case 27: Exit Sub
    End Select
    If kind And 2048 Then Exit Sub                                       ' ES_READONLY
    Select Case Code
    Case 8
        If mAnchor <> mCaret Then Remove First(), Last() - First() Else Remove PlaceBefore(mCaret), mCaret - PlaceBefore(mCaret)
    Case 22: Ask 770
    Case 24: AskCut
    Case 26: Ask 772
    Case 13, 10: If mMulti Then Insert vbCrLf, True
    Case 9: If mMulti Then Insert vbTab, True
    Case Is >= 32
        s = ChrW$(Code)
        If (kind And 8192) <> 0 And (Code < 48 Or Code > 57) Then Win32.MessageBeep 0: Exit Sub      ' ES_NUMBER
        Insert s, True
    End Select
End Sub

Private Function Cased(ByVal Text As String) As String
    Dim kind As Long
    kind = Style()
    Cased = Text
    If kind And 8 Then Cased = UCase$(Text)                            ' ES_UPPERCASE, ES_LOWERCASE
    If kind And 16 Then Cased = LCase$(Text)
End Function

' The text in the making is Text now: it stands where the caret was, in the colors of the selection. Undo does not know of it.
Private Sub Compose(ByVal Text As String)
    If (Style() And 2048) <> 0 Then Exit Sub
    If Not mComposes Then
        If Text = "" Then Exit Sub
        Remove First(), Last() - First()
        mComposes = True: mComposeAt = mCaret: mComposeLen = 0
    End If
    If mComposeLen = 0 And Text = "" Then Exit Sub
    Change mComposeAt, mComposeLen, StrPtr(Text), Len(Text)
    mComposeLen = Len(Text)
    MoveTo mComposeAt + Smaller(InputMethods.CaretInPart(), mComposeLen), False
    Told
End Sub

' ---------------------------------------------------------------- the clipboard

' The keys ask by message, as Windows' text box does: a program that gets the messages may refuse.
Private Sub Ask(ByVal Msg As Long)
    Win32.SendMessageW mWnd, Msg, 0, 0
End Sub

Private Sub AskCut()
    If mAnchor <> mCaret Then Ask 768
End Sub

Private Sub Copy()
    If mAnchor <> mCaret And mSecret = 0 Then SetEditClip mText.Part(First(), Last() - First())
End Sub

Private Sub Cut()
    If mAnchor = mCaret Or mSecret <> 0 Or (Style() And 2048) <> 0 Then Exit Sub
    Copy
    Remove First(), Last() - First()
End Sub

Private Sub Paste()
    Dim s As String, k As Long
    If Style() And 2048 Then Exit Sub
    s = EditClip()
    If Not mMulti Then
        k = InStr(s, vbCr)
        If k > 0 Then s = Left$(s, k - 1)
    End If
    If s <> "" Then Insert s
End Sub

' ---------------------------------------------------------------- the mouse

' From where to where the word before At goes, or the one that begins there when none is before, with the white space behind it.
Private Sub WordAt(ByVal Row As Long, ByVal At As Long, ByRef A As Long, ByRef B As Long, Optional ByVal Behind As Boolean)
    Dim starts As Boolean
    If mSecret <> 0 Then A = 0: B = mText.Count: Exit Sub
    B = At
    If At = RowStart(Row) Then starts = At = 0 Or IsLineStart(At) Or IsStop(At) Or IsWhite(mText.CodeAt(At))
    If Behind Then starts = starts Or IsStop(At) Or LineEnd(At) > 0
    If starts Then
        A = SkipWhite(At)
        B = NextStop(A)
        If LineEnd(A) > 0 Then B = WordAfter(A)                          ' an empty line
    Else
        A = WordBefore(At)
        If Not IsStop(At) Then B = NextStop(At)
    End If
End Sub

Private Sub MouseDown(ByVal X As Long, ByVal Y As Long, ByVal Shift As Boolean)
    Win32.SetCapture mWnd
    mByWords = False
    MoveToX RowAt(Y), X, Shift
    TakeFocus
End Sub

Private Sub TakeFocus()
    If Win32.GetFocus() <> mWnd Then Win32.SetFocus mWnd
End Sub

Private Sub MouseDrag(ByVal X As Long, ByVal Y As Long)
    Dim row As Long, at As Long, a As Long, b As Long
    If mMulti Then DragOutside Y
    row = RowAt(Y)
    If Not mByWords Then MoveToX row, X, True: Exit Sub
    at = CharAt(row, X)
    If at <= mWordA Then                                                 ' to the start of the word that at is in, or before
        a = at
        If mSecret = 0 Then a = SkipWhite(at)
        If a = at Then If Not (at = 0 Or IsStop(at) Or IsLineStart(at) Or LineEnd(at) > 0) Then a = WordBefore(at)
        SelectFrom mWordB, a, EndsIn(row, a)
    Else
        WordAt row, at, a, b
        If at = RowStart(row) Then If IsLineStart(at) Then b = SkipWhite(at) Else b = at
        If b < mWordB Then b = mWordB
        SelectFrom mWordA, b, EndsIn(row, b)
    End If
    If mMulti Then If Y <= mT Then ScrollRows 0, 0 Else If Y >= mB Then ScrollRows 1, 0
    Follow , True
End Sub

' While the mouse is above or below the text a timer goes on scrolling: the farther away, the faster.
Private Sub DragOutside(ByVal Y As Long)
    Dim far As Long
    If Y < mT Then far = mT - Y Else If Y >= mB Then far = Y - mB
    StopTimer
    If far = 0 Then Exit Sub
    far = 400 - 16 * far
    If far < 10 Then far = 10
    mTiming = Win32.SetTimer(mWnd, 1, far, 0) <> 0
End Sub

Private Sub StopTimer()
    If mTiming Then Win32.KillTimer mWnd, 1
    mTiming = False
End Sub

' Delta: as WM_MOUSEWHEEL tells it, more than 0 for down or right. Parts of a step are kept for the next one.
Private Sub Wheel(ByVal Delta As Long, ByVal Keys As Long, ByVal Down As Boolean)
    Dim lines As Long, n As Long
    If Not mMulti Or (Keys And 12) <> 0 Then Exit Sub                    ' MK_SHIFT, MK_CONTROL
    lines = 3
    Win32.SystemParametersInfoW IIf(Down, 104, 108), 0, VarPtr(lines), 0            ' SPI_GETWHEELSCROLLLINES, SPI_GETWHEELSCROLLCHARS
    If lines < 0 Or lines > 100 Then lines = RowsShown()                 ' (a page)
    If (Delta < 0) <> (mWheel < 0) Then mWheel = 0
    mWheel = mWheel + Delta * lines
    n = mWheel \ 120
    mWheel = mWheel - n * 120
    If Down And n < 0 Then n = -Smaller(-n, IIf(RowsShown() > 1, RowsShown() - 1, 1))
    If Down Then ScrollBy n, 0 Else ScrollBy 0, n
End Sub

' Selects the word there; while the button is down the mouse adds whole words to it. With Shift the end of the selection goes to that
' of the word.
Private Sub DoubleClick(ByVal X As Long, ByVal Y As Long, ByVal Shift As Boolean)
    Dim row As Long, at As Long, a As Long, b As Long
    Win32.SetCapture mWnd
    mByWords = True
    row = RowAt(Y)
    at = CharAt(row, X)
    If at = mText.Count And IsLineStart(at) Then Exit Sub                ' (nothing there)
    WordAt row, at, a, b
    If Shift Then
        WordAt RowOf(mAnchor), mAnchor, mWordA, mWordB, True
        If mCaret <= mAnchor Then b = a
        SelectFrom mAnchor, b, EndsIn(row, b)
    Else
        mWordA = a: mWordB = b
        SelectFrom a, b, EndsIn(row, b)
    End If
    If mMulti Then mByWords = mAnchor <> mCaret
    If row >= mTop + RowsShown() Then ScrollRows 1, 0
    Follow , True
End Sub

' ---------------------------------------------------------------- the menu

' At: where on the screen; -1 when a key asked for it.
Private Sub ShowMenu(ByVal At As LongLong)
    Dim menu As LongLong, r(0 To 3) As Long, p(0 To 1) As Long, chosen As Long, some As Boolean, free As Boolean
    TakeFocus
    Win32.GetClientRect mWnd, VarPtr(r(0))
    p(0) = LowPlace(At): p(1) = HighPlace(At)
    If (At And &HFFFFFFFF^) = &HFFFFFFFF^ Then p(0) = r(2) \ 2: p(1) = r(3) \ 2: Win32.ClientToScreen mWnd, VarPtr(p(0))
    some = mAnchor <> mCaret
    free = (Style() And 2048) = 0
    menu = Win32.CreatePopupMenu()
    AddItem menu, 772, "&Undo", mCanUndo And free
    AddItem menu, 0, "", False
    AddItem menu, 768, "Cu&t", some And free And mSecret = 0
    AddItem menu, 769, "&Copy", some And mSecret = 0
    AddItem menu, 770, "&Paste", free And EditCanPaste()
    AddItem menu, 771, "&Delete", some And free
    AddItem menu, 0, "", False
    AddItem menu, 177, "Select &All", mText.Count > 0 And Last() - First() < mText.Count
    chosen = Win32.TrackPopupMenu(menu, 256, p(0), p(1), 0, mWnd, 0)     ' TPM_RETURNCMD
    Win32.DestroyMenu menu
    If chosen <> 0 And mWnd <> 0 Then Win32.SendMessageW mWnd, chosen, 0, IIf(chosen = 177, -1, 0)
End Sub

' The number of an item is the message that does it; 0 for a line.
Private Sub AddItem(ByVal Menu As LongLong, ByVal Number As Long, ByVal Text As String, ByVal Enabled As Boolean)
    Dim d(0 To 9) As LongLong, p As LongLong                             ' MENUITEMINFOW
    p = VarPtr(d(0))
    MemLong(p) = 80
    MemLong(p + 4) = &H143                                               ' MIIM_STATE, ID, STRING, FTYPE
    If Number = 0 Then MemLong(p + 8) = &H800                            ' MFT_SEPARATOR
    If Not Enabled Then MemLong(p + 12) = 3                              ' MFS_GRAYED
    MemLong(p + 16) = Number
    d(7) = StrPtr(Text)
    Win32.InsertMenuItemW Menu, Win32.GetMenuItemCount(Menu), 1, p
End Sub

' ---------------------------------------------------------------- the messages

Private Sub Create(ByVal Text As LongLong)
    Dim n As Long
    ' a text that is not at the left has no bar below
    If mMulti And (Style() And 3) <> 0 Then Win32.SetWindowLongPtrW mWnd, -16, Style() And Not &H100000
    PlaceText
    n = LengthAt(Text)
    SetAll Text, n
    If n > 0 And Not mMulti Then Tell &H400: Tell &H300
End Sub

' False: Windows does the rest.
Friend Function Message(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongLong) As Boolean
    Message = True
    Select Case Msg
    Case 1: Create MemLongLong(L + 56): Result = 1
    Case 5: If mWnd <> 0 Then Resized
    Case 7: GotFocus
    Case 8: LostFocus
    Case 10: ShowAll: Result = 1
    Case 12: Result = NewText(L)
    Case 13: Result = GiveText(W, L)
    Case 14: Result = mText.Count
    Case 15: PaintWindow
    Case 20: EraseAll W: Result = 1
    Case 48: NewFont W: Result = 1
    Case 49: Result = mFont
    Case 135: Result = IIf(mMulti, 141, 137)
    Case 256: KeyDown W And 65535: Result = 1
    Case 260                                                             ' WM_SYSKEYDOWN: Alt+Backspace
        Message = W = 8
        If W = 8 Then Ask 772: Result = 1
    Case 262: Message = W = 8
    Case 269: mComposes = False: mComposeLen = 0
    Case 270: Compose "": mComposes = False
    Case 271                                                             ' (what came of it is typed then)
        If (L And &H800) <> 0 Then Compose "": mComposes = False: Message = False Else Compose InputMethods.PartOf(8)
    Case 258: KeyChar W And 65535: Result = 1
    Case 512: mMouse = L: If Win32.GetCapture() = mWnd Then MouseDrag LowPlace(L), LowPlace(L \ 65536)
        Result = 1
    Case 513
        If mComposes Then SettleComposition
        MouseDown LowPlace(L), LowPlace(L \ 65536), (W And 4) <> 0: Result = 1
    Case 514: If Win32.GetCapture() = mWnd Then Win32.ReleaseCapture
        Result = 1
    Case 515: DoubleClick LowPlace(L), LowPlace(L \ 65536), (W And 4) <> 0: Result = 1
    Case 275                                                             ' WM_TIMER: the mouse is still outside
        Message = W = 1
        If W = 1 Then If mTiming Then MouseDrag LowPlace(mMouse), LowPlace(mMouse \ 65536)
    Case 522: Wheel -HighPlace(W), W And 65535, (Style() And &H200000) <> 0: Result = -CLng(mMulti And (W And 12) = 0)
    Case 526: Wheel HighPlace(W), W And 65535, False: Result = -CLng(mMulti And (W And 12) = 0)
    Case 533: StopTimer: Message = False
    Case 123: ShowMenu L
    Case 125                                                             ' WM_STYLECHANGED: from right to left now, or no longer
        If W = -20 Then If (MemLong(L) Xor MemLong(L + 4)) And &H3000 Then ShowAll: PutCaret
    Case 768: Cut
    Case 769: Copy
    Case 770: Paste
    Case 771: If (Style() And 2048) = 0 And Win32.GetCapture() <> mWnd Then Remove First(), Last() - First()
    Case 772: Undo: Result = 1
    Case 792: Paint W, -2147483647, 2147483647: PutCaret
    Case 276: If mMulti Then Result = Moved(ScrollAside(W And 65535, (W \ 65536) And 65535)): PutCaret
    Case 277: If mMulti Then Result = Moved(ScrollRows(W And 65535, (W \ 65536) And 65535)): PutCaret
    Case 176 To 215: Result = EditMessage(Msg, W, L)
    Case Else: Message = False
    End Select
End Function

Private Function HighPlace(ByVal N As LongLong) As Long
    HighPlace = LowPlace(N \ 65536)
End Function

Private Function LowPlace(ByVal N As LongLong) As Long
    LowPlace = N And 65535
    If LowPlace > 32767 Then LowPlace = LowPlace - 65536
End Function

Private Function EditMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim a As Long, b As Long
    Select Case Msg
    Case 176                                                             ' EM_GETSEL
        If W <> 0 Then MemLong(W) = First()
        If L <> 0 Then MemLong(L) = Last()
        a = First(): b = Last()
        If a > 65535 Or b > 65535 Then EditMessage = -1 Else EditMessage = a + b * 65536^
    Case 177: SelectBy W, L: EditMessage = 1
    Case 178                                                             ' EM_GETRECT
        MemLong(L) = mL: MemLong(L + 4) = mT: MemLong(L + 8) = mR: MemLong(L + 12) = mB
        EditMessage = 1
    Case 179, 180                                                        ' EM_SETRECT, EM_SETRECTNP
        If mMulti Then SetPlace L, Msg = 179: EditMessage = 1
    Case 181: If mMulti Then EditMessage = Moved(ScrollRows(W And 65535, 0)): PutCaret
    Case 182                                                             ' EM_LINESCROLL
        If mMulti Then ScrollBy L, W: EditMessage = 1
    Case 183: Follow True: EditMessage = -CLng(mMulti)
    Case 184: EditMessage = -CLng(mChanged)
    Case 185: mChanged = W <> 0: EditMessage = 1
    Case 186: EditMessage = RowCount()
    Case 187                                                             ' EM_LINEINDEX
        If Not mMulti Then Exit Function
        If W = -1 Then
            EditMessage = RowStart(CaretRow())
        ElseIf W < 0 Or W >= RowCount() Then
            EditMessage = -1
        Else
            EditMessage = RowStart(W)
        End If
    Case 193                                                             ' EM_LINELENGTH
        If W = -1 Then
            a = RowOf(First()): b = RowOf(Last())
            EditMessage = First() - RowStart(a) + RowStop(b) - Last()
        Else
            a = RowOf(AsPlace(W))
            EditMessage = RowStop(a) - RowStart(a)
        End If
    Case 194: ReplaceBy TextFrom(L), W <> 0: EditMessage = 1
    Case 196: EditMessage = GiveRow(W, L)
    Case 197                                                             ' EM_SETLIMITTEXT
        mLimit = W And &HFFFFFFFF^
        If mMulti Then
            If mLimit = 0 Then mLimit = &HFFFFFFFF^
        ElseIf mLimit = 0 Or mLimit > 2147483646 Then
            mLimit = 2147483646
        End If
        EditMessage = 1
    Case 198: EditMessage = -CLng(mCanUndo)
    Case 199: EditMessage = -CLng(mCanUndo Or Not mMulti): Undo
    Case 200: If mMulti Then ShowBreaks W <> 0: EditMessage = -CLng(W <> 0)
    Case 201: If W = -1 Then EditMessage = RowOf(First()) Else EditMessage = RowOf(AsPlace(W))
    Case 203: If mMulti Then SetTabs Signed(W), L: EditMessage = 1
    Case 204                                                             ' EM_SETPASSWORDCHAR
        mSecret = W And 65535
        ChangeStyle 32, mSecret <> 0
        mOff = OffNow()
        EditMessage = 1
    Case 205: ForgetUndo: EditMessage = 1
    Case 206: EditMessage = mTop
    Case 207: ChangeStyle 2048, W <> 0: EditMessage = 1
    Case 210: EditMessage = mSecret
    Case 211: SetMargins W, L
    Case 212: EditMessage = mLeftIn + mRightIn * 65536
    Case 213: EditMessage = mLimit
    Case 214                                                             ' EM_POSFROMCHAR
        If W < 0 Or W >= mText.Count Then EditMessage = -1: Exit Function
        a = RowOf(W)
        If mMulti Then b = YOf(a)
        EditMessage = b * 65536^ Or (XOf(a, W) And 65535)
    Case 215                                                             ' EM_CHARFROMPOS
        EditMessage = PlaceUnder(LowPlace(L), LowPlace(L \ 65536))
    End Select
End Function

Private Function PlaceUnder(ByVal X As Long, ByVal Y As Long) As LongLong
    Dim r(0 To 3) As Long, row As Long
    PlaceUnder = -1
    Win32.GetClientRect mWnd, VarPtr(r(0))
    If X < 0 Or Y < 0 Or X >= r(2) Or Y >= r(3) Then Exit Function
    row = RowAt(Y)
    PlaceUnder = (CharAt(row, X) And 65535) + (row And 65535) * 65536^
End Function

Private Function AsPlace(ByVal W As LongLong) As Long
    AsPlace = mText.Count
    If W >= 0 And W < AsPlace Then AsPlace = W
End Function

Private Function TextFrom(ByVal Address As LongLong) As String
    Dim n As Long, s As LongLong
    n = LengthAt(Address)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    MemCopy s, Address, n * 2 + 2
    TextFrom = StrTake(s)
End Function

Private Sub SelectBy(ByVal A As LongLong, ByVal B As LongLong)
    Dim k As LongLong, n As Long
    n = mText.Count
    A = A And &HFFFFFFFF^: B = B And &HFFFFFFFF^
    If A = &HFFFFFFFF^ Then SelectFrom mCaret, mCaret: PutCaret: Exit Sub
    If A > B And Not mMulti Then k = A: A = B: B = k                     ' (in several lines the caret goes to B, wherever that is)
    If A > n Then A = n
    If B > n Then B = n
    SelectFrom A, B
    If mMulti Then PutCaret Else Follow
End Sub

Private Sub ReplaceBy(ByVal Text As String, ByVal Undoable As Boolean)
    If Text = "" And First() = Last() Then
        ForgetUndo
        If Not mMulti Then Told
    Else
        If First() = Last() And mText.Count >= mLimit Then ForgetUndo
        Insert Text
        If Not Undoable Then ForgetUndo
    End If
End Sub

Private Sub ScrollBy(ByVal Rows As LongLong, ByVal Letters As LongLong)
    Dim r As LongLong, x As LongLong
    r = mTop + Signed(Rows)
    If r > MostTop() Then r = MostTop()
    If r < 0 Then r = 0
    x = mOff + Signed(Letters) * CLngLng(mAvg)
    If x > MostOff() Then x = MostOff()
    If x < 0 Then x = 0
    ScrollTo r, x
    SetBars
    PutCaret
End Sub

' The low half, as a number that can be below 0.
Private Function Signed(ByVal N As LongLong) As Long
    MemLong(VarPtr(Signed)) = MemLong(VarPtr(N))
End Function

Private Sub SetTabs(ByVal N As Long, ByVal List As LongLong)
    Dim i As Long
    If N < 0 Then N = 0
    mTabCount = N
    If N > 0 Then
        ReDim mTabs(0 To N - 1)
        For i = 0 To N - 1: mTabs(i) = Larger(MemLong(List + i * 4) * CLngLng(mAvg) \ 4 And &HFFFFFF, 1): Next
    End If
    LayAll
    AfterChange
End Sub

Private Sub ChangeStyle(ByVal Flag As Long, ByVal Turn As Boolean)
    If Turn Then Win32.SetWindowLongPtrW mWnd, -16, Style() Or Flag Else Win32.SetWindowLongPtrW mWnd, -16, Style() And Not Flag
    ShowAll
End Sub

' Copies a row without a closing zero; its first two bytes say how many characters there is room for.
Private Function GiveRow(ByVal Row As LongLong, ByVal Target As LongLong) As Long
    Dim room As Long
    If Not mMulti Then Row = 0
    If Row < 0 Or Row >= RowCount() Then Exit Function
    room = MemInteger(Target) And 65535
    GiveRow = RowStop(Row) - RowStart(Row)
    If GiveRow > room Then GiveRow = room
    mText.CopyTo RowStart(Row), GiveRow, Target
End Function

Private Function GiveText(ByVal Room As LongLong, ByVal Target As LongLong) As Long
    If Room <= 0 Or Target = 0 Then Exit Function
    GiveText = mText.Count
    If GiveText > Room - 1 Then GiveText = Room - 1
    mText.CopyTo 0, GiveText, Target
    MemInteger(Target + GiveText * 2^) = 0
End Function

Private Function NewText(ByVal Source As LongLong) As Long
    SetAll Source, LengthAt(Source)
    NewText = 1
    If Not mMulti Then Tell &H400: Tell &H300
End Function

Private Sub NewFont(ByVal Font As LongLong)
    mFont = Font
    ReadFont
    If mScalable Then SetMargins 3, &HFFFFFFFF^ Else PlaceText
    LayAll
    AfterChange True
    ShowAll
    If mFocus Then Win32.CreateCaret mWnd, 0, 1, mHigh: Win32.ShowCaret mWnd
End Sub

Private Sub SetMargins(ByVal Which As LongLong, ByVal Wide As LongLong)
    Dim a As Long, b As Long, neg(0 To 2) As Long, r(0 To 3) As Long, oldLeft As Long, oldRight As Long
    a = Wide And 65535: b = (Wide \ 65536) And 65535
    If a = 65535 Or b = 65535 Then                                       ' EC_USEFONTINFO
        OpenDc
        Win32.GetCharWidthInfo mDc, VarPtr(neg(0))
        CloseDc
        Win32.GetClientRect mWnd, VarPtr(r(0))
        If a = 65535 Then a = Smaller(-neg(0), mAvg \ 2)
        If b = 65535 Then b = Smaller(-neg(1), mAvg \ 2)
        If r(2) - a - b < 2 * mAvg Or mMulti And mB = 0 Then a = 0: b = 0
    End If
    oldLeft = mLeftIn: oldRight = mRightIn
    If Which And 1 Then mLeftIn = a
    If Which And 2 Then mRightIn = b
    If mPlaced Then
        mL = mL + mLeftIn - oldLeft: mR = mR - mRightIn + oldRight
    Else
        PlaceText
    End If                                                               ' (the rows stay as they are until something else changes, as in Windows)
    ShowAll
End Sub

' The text gets a place of the program's own, until the size of the window changes.
Private Sub SetPlace(ByVal Rect As LongLong, ByVal Redraw As Boolean)
    If Rect = 0 Then
        PlaceText
    Else
        If MemLong(Rect + 8) - MemLong(Rect) <= 2 * EdgeWide() Then Exit Sub
        mPlaced = True
        PlaceIn Rect, 0, 0
    End If
    If mWrap Then LayAll
    AfterChange
    If Redraw Then ShowAll
End Sub

' EM_FMTLINES: CR CR LF stand in the text where a row goes on in the next one, or they are taken out again.
Private Sub ShowBreaks(ByVal Turn As Boolean)
    Dim row As Long, at As Long, s As String
    If Turn = mBreaks Then Exit Sub
    mBreaks = Turn
    s = vbCr & vbCrLf
    If Turn Then
        For row = mRows.Count - 1 To 1 Step -1
            If Not IsHard(row) Then mText.Change mRows.StartOf(row), 0, StrPtr(s), 3
        Next
    Else
        at = mText.LineFeed(0)
        Do While at < mText.Count
            If at > 1 Then If mText.CodeAt(at - 1) = 13 And mText.CodeAt(at - 2) = 13 Then mText.Change at - 2, 3, 0, 0: at = at - 3
            at = mText.LineFeed(at + 1)
        Loop
    End If
    mRows.SetLength 1, mText.Count
    If mCaret > mText.Count Then mCaret = mText.Count
    If mAnchor > mText.Count Then mAnchor = mText.Count
    LayAll
    AfterChange
End Sub

Private Function Larger(ByVal A As Long, ByVal B As Long) As Long
    Larger = A
    If B > A Then Larger = B
End Function

Private Function Smaller(ByVal A As Long, ByVal B As Long) As Long
    Smaller = A
    If B < A Then Smaller = B
End Function

Private Sub Resized()
    PlaceText
    If mWrap Then LayAll
    AfterChange
    ShowAll
End Sub

Private Sub MakeCaret()
    Win32.CreateCaret mWnd, 0, 1, mHigh
    PutCaret
    Win32.ShowCaret mWnd
End Sub

Private Sub GotFocus()
    mFocus = True
    MakeCaret
    If mAnchor <> mCaret Then ShowAll
    Tell &H100
End Sub

Private Sub LostFocus()
    mFocus = False
    Win32.DestroyCaret
    If mAnchor <> mCaret Then ShowAll
    Tell &H200
End Sub
